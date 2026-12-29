"""Administrator-only portal data backup and guarded full reset.

No schema initialization/migration is invoked here, so legacy ERP values can
also be backed up and cleared. All destructive work is one transaction.
"""
from __future__ import annotations

import base64
import hashlib
import hmac
import io
import json
import time
import zipfile
from datetime import datetime, timezone

PORTAL_TABLES = (
    "app_settings", "review_runs", "guides", "master_students",
    "student_intake_staging", "students", "panels", "panel_marks",
    "guide_marks", "audit_log", "guide_criteria", "panel_criteria",
    "panel_mark_details", "guide_mark_details", "panel_submissions",
    "guide_submissions", "selection_config", "guide_selections",
    "guide_change_requests", "project_submissions", "student_project_access",
    "guide_selection_config", "gs_students", "gs_guides",
    "gs_guide_selections", "gs_guide_change_requests",
)
CLOSED_SETTINGS = ("PROJECT_SUBMISSIONS_OPEN", "GUIDE_CHANGE_REQUESTS_ENABLED", "GUIDE_ENTRY_ENABLED")
CONFIRMATION = "CLEAR ALL PORTAL DATA"
BACKUP_TTL = 15 * 60
MAX_RAW_BYTES = 96 * 1024 * 1024
PREFIX = "adm_full_reset_"


class ResetError(RuntimeError):
    pass


def _q(value):
    return '"' + str(value).replace('"', '""') + '"'


def _table(name):
    return '"public".' + _q(name)


def _query(conn, sql, params=None, **kwargs):
    from sqlalchemy import text
    return conn.execute(text(sql), params or {}, **kwargs)


def _configure(conn):
    for setting in (
        "lock_timeout = '20s'", "statement_timeout = '5min'",
        "row_security = off", "TimeZone = 'UTC'", "DateStyle = 'ISO, YMD'",
        "IntervalStyle = 'postgres'", "bytea_output = 'hex'",
        "extra_float_digits = 3",
    ):
        _query(conn, "SET LOCAL " + setting)


def _inventory(conn):
    # The allowlist is fixed in code; any unrelated table is never targeted.
    rows = _query(conn, """
        SELECT c.relname, c.relkind, c.relispartition,
               EXISTS (SELECT 1 FROM pg_inherits i
                       WHERE i.inhrelid=c.oid OR i.inhparent=c.oid) AS inherited
        FROM pg_class c JOIN pg_namespace n ON n.oid=c.relnamespace
        WHERE n.nspname='public' AND c.relname::text=ANY(:names)
        ORDER BY c.relname
    """, {"names": list(PORTAL_TABLES)}).all()
    tables = tuple(sorted(r[0] for r in rows))
    if not {"guides", "master_students", "app_settings"}.issubset(tables):
        raise ResetError("Expected SCORE portal tables were not found. Nothing was cleared.")
    if any(kind != "r" or partition or inherited for _, kind, partition, inherited in rows):
        raise ResetError("Unexpected table structure; ask the database administrator to review it.")
    return tables


def _lock(conn, exclusive):
    _configure(conn)
    tables = _inventory(conn)
    # SHARE blocks normal writes during backup; ACCESS EXCLUSIVE blocks all
    # concurrent table access during the final comparison and reset.
    mode = "ACCESS EXCLUSIVE" if exclusive else "SHARE"
    _query(conn, "LOCK TABLE " + ", ".join("ONLY " + _table(t) for t in tables) + " IN " + mode + " MODE")
    if _inventory(conn) != tables:
        raise ResetError("Portal schema changed. Prepare a new backup.")
    return tables


def _metadata(conn, tables):
    columns = {t: [] for t in tables}
    sequences = {}
    for t in tables:
        rows = _query(conn, """
            SELECT a.attname, a.attgenerated, a.attidentity,
                   pg_catalog.format_type(a.atttypid,a.atttypmod),
                   sn.nspname, s.relname
              FROM pg_class c JOIN pg_namespace n ON n.oid=c.relnamespace
              JOIN pg_attribute a ON a.attrelid=c.oid
              LEFT JOIN pg_class s ON s.oid=to_regclass(
                  pg_get_serial_sequence(format('%I.%I',n.nspname,c.relname),a.attname))
              LEFT JOIN pg_namespace sn ON sn.oid=s.relnamespace
             WHERE n.nspname='public' AND c.relname=:t AND a.attnum>0 AND NOT a.attisdropped
             ORDER BY a.attnum
        """, {"t": t}).all()
        columns[t] = [tuple(r[:4]) for r in rows]
        for r in rows:
            if r[4] is not None:
                qualified = _q(r[4]) + "." + _q(r[5])
                if qualified not in sequences:
                    state = _query(conn, "SELECT last_value,is_called FROM " + qualified).one()
                    sequences[qualified] = (int(state[0]), bool(state[1]))
    for t, expected in {"guides": {"guide_erp"}, "master_students": {"reg_no"},
                        "app_settings": {"key", "value"}}.items():
        if not expected.issubset({c[0] for c in columns[t]}):
            raise ResetError("Expected SCORE portal columns were not found.")

    fk = _query(conn, """
        SELECT cn.nspname,c.relname,pn.nspname,p.relname
          FROM pg_constraint f
          JOIN pg_class c ON c.oid=f.conrelid JOIN pg_namespace cn ON cn.oid=c.relnamespace
          JOIN pg_class p ON p.oid=f.confrelid JOIN pg_namespace pn ON pn.oid=p.relnamespace
         WHERE f.contype='f' AND ((cn.nspname='public' AND c.relname::text=ANY(:names))
                               OR (pn.nspname='public' AND p.relname::text=ANY(:names)))
         ORDER BY 1,2,3,4
    """, {"names": list(tables)}).all()
    dependencies = {t: set() for t in tables}
    for cs, c, ps, p in fk:
        if (cs, c) == (ps, p):
            raise ResetError("Self-referencing tables require a database administrator's full backup.")
        if cs != "public" or ps != "public" or c not in dependencies or p not in dependencies:
            raise ResetError("A foreign key links portal data to a table outside the reset scope. No reset is allowed.")
        dependencies[c].add(p)
    triggers = _query(conn, """
        SELECT c.relname FROM pg_trigger g JOIN pg_class c ON c.oid=g.tgrelid
        JOIN pg_namespace n ON n.oid=c.relnamespace
        WHERE n.nspname='public' AND c.relname::text=ANY(:names)
          AND NOT g.tgisinternal AND g.tgenabled<>'D' AND (g.tgtype::integer & 32)<>0
    """, {"names": list(tables)}).all()
    if triggers:
        raise ResetError("A portal table has a TRUNCATE trigger. Ask the database administrator to review it.")
    ordered = []
    while dependencies:
        ready = sorted(t for t, parents in dependencies.items() if not parents)
        if not ready:
            raise ResetError("Circular table dependencies require a database administrator's full backup.")
        for t in ready:
            ordered.append(t)
            del dependencies[t]
        for parents in dependencies.values():
            parents.difference_update(ready)
    return columns, sequences, ordered


def _pack_json(value):
    return json.dumps(value, ensure_ascii=False, sort_keys=True, separators=(",", ":")).encode("utf-8")


def _digest_add(digest, raw):
    digest.update(len(raw).to_bytes(8, "big"))
    digest.update(raw)


def _insert_sql(table, columns, raw):
    writable = [c for c in columns if not c[1]]
    if not writable:
        return f"INSERT INTO {_table(table)} DEFAULT VALUES;\n"
    names = ", ".join(_q(c[0]) for c in writable)
    fields = ", ".join("r." + _q(c[0]) for c in writable)
    override = " OVERRIDING SYSTEM VALUE" if any(c[2] == "a" for c in writable) else ""
    encoded = base64.b64encode(raw).decode("ascii")
    # Base64 avoids interpolating user data containing SQL quotes, colons or
    # dollar-quote delimiters. PostgreSQL converts JSON to actual column types.
    return (f"INSERT INTO {_table(table)} ({names}){override} SELECT {fields} "
            f"FROM jsonb_populate_record(NULL::{_table(table)}, "
            f"convert_from(decode('{encoded}','base64'),'UTF8')::jsonb) AS r;\n")


def _restore_header(tables):
    sql = ["-- Restore only into an empty, compatible SCORE schema (prefer staging).\n",
           "BEGIN;\nSET LOCAL row_security=off;\nSET LOCAL TimeZone='UTC';\n",
           "LOCK TABLE " + ", ".join("ONLY " + _table(t) for t in tables) + " IN ACCESS EXCLUSIVE MODE;\n",
           "DO $score_restore$ BEGIN\n"]
    for t in tables:
        if t == "app_settings":
            allowed = ",".join("'" + k + "'" for k in CLOSED_SETTINGS)
            sql.append(f"IF EXISTS (SELECT 1 FROM {_table(t)} WHERE key NOT IN ({allowed}) OR value IS DISTINCT FROM 'false') THEN RAISE EXCEPTION 'Target has existing app settings'; END IF;\n")
        else:
            sql.append(f"IF EXISTS (SELECT 1 FROM {_table(t)}) THEN RAISE EXCEPTION 'Target table {t} is not empty'; END IF;\n")
    sql += ["END; $score_restore$;\n", 'DELETE FROM "public"."app_settings";\n']
    return "".join(sql)


def _snapshot(conn, tables, backup=None):
    columns, sequences, order = _metadata(conn, tables)
    identity = _query(conn, "SELECT current_database(), oid FROM pg_database WHERE datname=current_database()").one()
    digest = hashlib.sha256()
    _digest_add(digest, _pack_json([list(identity), tables, columns, sequences, order]))
    counts = {}
    total_bytes = 0
    if backup is not None:
        backup.write(_restore_header(tables).encode("utf-8"))
    for t in order:
        _digest_add(digest, t.encode())
        count = 0
        # Stable ordering includes repeated identical rows; no reliance on
        # physical order or primary keys. Stream large PDF-containing rows.
        rows = _query(conn, f'SELECT j FROM (SELECT to_jsonb(t)::text AS j FROM ONLY {_table(t)} AS t) AS snapshot ORDER BY j COLLATE "C"',
                      execution_options={"stream_results": True, "max_row_buffer": 16})
        try:
            for row in rows:
                raw = row[0].encode("utf-8")
                total_bytes += len(raw)
                if total_bytes > MAX_RAW_BYTES:
                    raise ResetError("Backup exceeds the in-app size limit. Use a full database backup and the reviewed SQL reset instead.")
                _digest_add(digest, raw)
                count += 1
                if backup is not None:
                    backup.write(_insert_sql(t, columns[t], raw).encode("utf-8"))
        finally:
            rows.close()
        counts[t] = count
        _digest_add(digest, str(count).encode("ascii"))
    if backup is not None:
        for sequence, (last, called) in sorted(sequences.items()):
            literal = sequence.replace("'", "''")
            backup.write(f"SELECT pg_catalog.setval('{literal}'::regclass,{last},{str(called).lower()});\n".encode())
        backup.write(b"COMMIT;\n")
    return digest.hexdigest(), counts


def _make_backup(engine):
    archive = io.BytesIO()
    created = datetime.now(timezone.utc).isoformat()
    with engine.begin() as conn, zipfile.ZipFile(archive, "w", zipfile.ZIP_DEFLATED, compresslevel=6) as z:
        tables = _lock(conn, exclusive=False)
        with z.open("restore.sql", "w") as restore:
            digest, counts = _snapshot(conn, tables, restore)
        manifest = {"created_utc": created, "scope": "SCORE portal tables only",
                    "tables": counts, "snapshot_sha256": digest}
        z.writestr("manifest.json", json.dumps(manifest, indent=2))
        z.writestr("README.txt", (
            "CONFIDENTIAL: Includes student and faculty personal data, marks, PDF bytes, and access hashes.\n"
            "Keep this archive in secure storage. This is a logical data backup, not a full Supabase backup.\n"
            "It excludes schema definitions, Auth, Storage, app source and Streamlit secrets.\n"
            "To restore, use an EMPTY database with the identical pre-reset schema (prefer staging).\n"
            "Review restore.sql and run it as a whole with a PostgreSQL client, stopping on error.\n"
            "It rejects populated portal tables, except the three closed-switch defaults.\n"
            "Legacy prefixed ERP data requires the original compatible schema.\n"
            "Do not run the restore on an active portal. Sequence setval calls are not transactional.\n"
            "Validate counts and application behavior before using any restored database.\n"
        ))
    return {"data": archive.getvalue(), "digest": digest, "counts": counts,
            "created": created, "prepared_at": time.time()}


def _clear(engine, expected_digest):
    with engine.begin() as conn:
        tables = _lock(conn, exclusive=True)
        current_digest, counts = _snapshot(conn, tables)
        if not hmac.compare_digest(current_digest, expected_digest):
            raise ResetError("Portal data changed since your backup. Prepare and download a new backup.")
        _query(conn, "TRUNCATE TABLE " + ", ".join("ONLY " + _table(t) for t in tables)
               + " RESTART IDENTITY RESTRICT")
        for t in tables:
            if _query(conn, "SELECT count(*) FROM ONLY " + _table(t)).scalar_one() != 0:
                raise ResetError(f"Reset verification failed for {t}; transaction rolled back.")
        for key in CLOSED_SETTINGS:
            _query(conn, 'INSERT INTO "public"."app_settings" (key,value) VALUES (:key,\'false\') '
                         'ON CONFLICT (key) DO UPDATE SET value=EXCLUDED.value', {"key": key})
    return counts


def _eligible(backup, actor, downloaded, confirmed, phrase, now=None):
    now = time.time() if now is None else now
    return bool(backup and backup.get("actor") == actor
                and 0 <= now - backup["prepared_at"] <= BACKUP_TTL
                and downloaded and confirmed and phrase == CONFIRMATION)


def render():
    import streamlit as st
    import admin_auth
    import db

    admin_auth.require_admin()
    st.subheader("Clear All Portal Data")
    from admin_help import render_context
    render_context("reset")
    st.error("Permanent reset: all faculty, students, submissions and PDF abstracts, guide mappings, schedules, review runs, marks, criteria, access hashes and audit records will be removed.")
    st.write("Database tables, portal code, admin login and Supabase connection are preserved. New submissions, guide-change requests and guide marks will be closed.")
    st.warning("Before continuing, pause all portal activity and take a separate Supabase backup if available. Existing user sessions should be closed. Keep the downloaded backup confidential.")
    bkey, dkey, ckey, pkey = (PREFIX + k for k in ("backup", "downloaded", "confirmed", "phrase"))
    if st.button("Prepare Full Data Backup", key=PREFIX + "prepare", type="primary"):
        admin_auth.require_admin()
        for k in (bkey, dkey, ckey, pkey):
            st.session_state.pop(k, None)
        try:
            with st.spinner("Preparing a complete portal data snapshot…"):
                backup = _make_backup(db.get_engine())
            backup["actor"] = admin_auth.actor()
            st.session_state[bkey] = backup
        except ResetError as exc:
            st.error(str(exc))
        except Exception:
            st.error("Backup could not be prepared. No data changed. Ask the database administrator to check permissions and connection.")

    backup = st.session_state.get(bkey)
    if not backup:
        return
    if time.time() - backup["prepared_at"] > BACKUP_TTL or backup["actor"] != admin_auth.actor():
        for k in (bkey, dkey, ckey, pkey):
            st.session_state.pop(k, None)
        st.warning("The backup expired. Prepare a new one to continue.")
        return

    st.success(f"Backup prepared: {sum(backup['counts'].values()):,} records in {len(backup['counts'])} tables.")
    st.table([{"Table": t, "Records": n} for t, n in sorted(backup["counts"].items())])

    def downloaded():
        st.session_state[dkey] = True

    st.download_button("Download Full Portal Backup (.zip)", backup["data"],
                       file_name="SCORE_Portal_Backup_" + backup["created"][:19].replace(":", "-") + "Z.zip",
                       mime="application/zip", on_click=downloaded, key=PREFIX + "download")

    # Streamlit widget keys are cleared when backup is refreshed or cancelled.
    confirmed = st.checkbox("I have downloaded and securely saved the backup.", key=ckey,
                            disabled=not st.session_state.get(dkey, False))
    phrase = st.text_input("Type " + CONFIRMATION + " to confirm", key=pkey)
    eligible = _eligible(backup, admin_auth.actor(), st.session_state.get(dkey, False), confirmed, phrase)
    left, right = st.columns(2)
    if right.button("Cancel Reset", key=PREFIX + "cancel"):
        for k in (bkey, dkey, ckey, pkey):
            st.session_state.pop(k, None)
        st.rerun()
    if left.button("Permanently Clear All Portal Data", key=PREFIX + "execute",
                   disabled=not eligible, type="primary"):
        admin_auth.require_admin()
        if not _eligible(backup, admin_auth.actor(), st.session_state.get(dkey, False), confirmed, phrase):
            st.error("A fresh downloaded backup and explicit confirmation are required.")
            return
        try:
            with st.spinner("Checking backup and resetting portal data…"):
                removed = _clear(db.get_engine(), backup["digest"])
        except ResetError as exc:
            st.error(str(exc))
            return
        except Exception:
            st.error("Reset did not confirm success. Do not retry blindly; check the database and prepare a new backup.")
            return
        # Clear shared reference caches and every current-session upload,
        # prepared export and authentication state. Other browser sessions
        # cannot be forcibly signed out by Streamlit.
        st.cache_data.clear()
        for k in list(st.session_state):
            if k != "vit_portal_navigation":
                st.session_state.pop(k, None)
        st.session_state["portal_reset_success"] = sum(removed.values())
        st.rerun()
