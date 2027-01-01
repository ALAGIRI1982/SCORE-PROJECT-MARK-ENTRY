-- VIT SCORE: convert existing guide/faculty ERP keys to numeric TEXT.
-- BACK UP THE DATABASE and stop all portal writers before running this script.
-- Run the ENTIRE script in the Supabase SQL Editor using the database owner.
-- If any check or statement fails the transaction rolls back; do not continue
-- with deployment until the cause is resolved. No records are deleted.
-- Leading zeros remain part of the identifier; no casts to integer are used.

BEGIN;
SET LOCAL lock_timeout = '20s';
SET LOCAL statement_timeout = '10min';
SET LOCAL row_security = off;
SET LOCAL search_path = pg_catalog, public, pg_temp;

CREATE TEMP TABLE score_erp_fields (
    relid oid NOT NULL,
    column_name name NOT NULL,
    is_master boolean NOT NULL DEFAULT false,
    is_mixed_actor boolean NOT NULL DEFAULT false,
    PRIMARY KEY (relid, column_name)
) ON COMMIT DROP;

-- Temporary, session-only normalization function. NULL means unrecognised.
CREATE OR REPLACE FUNCTION pg_temp.score_numeric_erp(v text)
RETURNS text
LANGUAGE sql IMMUTABLE
AS $normalize$
    SELECT CASE
      WHEN v IS NULL THEN NULL
      WHEN btrim(v) = '' THEN ''
      WHEN btrim(v) ~* '^(ERP([[:space:]_-]*(ID|NO[.]?))?[[:space:]:#_-]*|ID[[:space:]:#_-]*)?[0-9]+([.]0+)?$'
      THEN regexp_replace(
             regexp_replace(btrim(v),
                '^(ERP([[:space:]_-]*(ID|NO[.]?))?[[:space:]:#_-]*|ID[[:space:]:#_-]*)', '', 'i'),
             '[.]0+$', '')
      ELSE NULL
    END;
$normalize$;

CREATE TEMP TABLE score_erp_fk_backup (
    fk_oid oid PRIMARY KEY,
    relid oid NOT NULL,
    column_name name NOT NULL,
    parent_relid oid NOT NULL,
    parent_column name NOT NULL,
    constraint_name name NOT NULL,
    definition text NOT NULL,
    comment_text text
) ON COMMIT DROP;

CREATE TEMP TABLE score_erp_counts (
    relid oid PRIMARY KEY,
    table_name text NOT NULL,
    rows_before bigint NOT NULL,
    rows_after bigint
) ON COMMIT DROP;

CREATE TEMP TABLE score_erp_updates (
    table_name text NOT NULL,
    column_name name NOT NULL,
    values_updated bigint NOT NULL
) ON COMMIT DROP;

DO $migration$
DECLARE
    r record;
    tname text;
    pname text;
    unknown_column text;
    invalid_count bigint;
    duplicates bigint;
    orphan_count bigint;
    changed bigint;
    row_count_now bigint;
    check_name text;
BEGIN
    -- Explicit schema contract from SCORE project source. Optional tables from
    -- older versions are included if present. Missing optional tables are fine.
    INSERT INTO pg_temp.score_erp_fields(relid,column_name,is_master,is_mixed_actor)
    SELECT c.oid, a.attname, v.is_master, v.is_actor
    FROM (VALUES
        ('guides','guide_erp',true,false),
        ('student_intake_staging','guide_erp',false,false),
        ('students','guide_erp',false,false),
        ('guide_marks','guide_erp',false,false),
        ('guide_mark_details','guide_erp',false,false),
        ('guide_submissions','guide_erp',false,false),
        ('guide_selections','guide_erp',false,false),
        ('guide_change_requests','old_guide_erp',false,false),
        ('guide_change_requests','new_guide_erp',false,false),
        ('guide_change_requests','responded_by',false,true),
        ('project_submissions','original_guide_erp',false,false),
        ('gs_guides','guide_id',true,false),
        ('gs_guide_selections','guide_id',false,false),
        ('gs_guide_change_requests','old_guide_id',false,false),
        ('gs_guide_change_requests','new_guide_id',false,false),
        ('gs_guide_change_requests','responded_by',false,true)
    ) AS v(table_name,column_name,is_master,is_actor)
    JOIN pg_namespace n ON n.nspname='public'
    JOIN pg_class c ON c.relnamespace=n.oid AND c.relname=v.table_name
                     AND c.relkind IN ('r','p')
    JOIN pg_attribute a ON a.attrelid=c.oid AND a.attname=v.column_name
                        AND a.attnum>0 AND NOT a.attisdropped;

    IF NOT EXISTS (
        SELECT 1 FROM pg_temp.score_erp_fields
        WHERE relid=to_regclass('public.guides') AND column_name='guide_erp' AND is_master
    ) THEN
        RAISE EXCEPTION 'Required public.guides.guide_erp column not found. No changes committed.';
    END IF;

    -- Capture all direct FK dependencies on these master keys, preserving
    -- original constraint definitions (actions, deferrability, validation).
    -- An unrecognised composite/partitioned/cross-schema FK causes a safe stop.
    FOR r IN
        SELECT fk.oid, fk.conrelid, fk.confrelid, fk.conname,
               fk.conkey, fk.confkey, fk.conparentid, fk.convalidated,
               src.relkind AS src_kind, src.relispartition AS src_partition,
               n.nspname AS src_schema,
               parent.attname AS parent_column,
               child.attname AS child_column,
               pg_get_constraintdef(fk.oid,false) AS fk_definition,
               obj_description(fk.oid,'pg_constraint') AS fk_comment
        FROM pg_constraint fk
        JOIN pg_temp.score_erp_fields f ON f.is_master AND f.relid=fk.confrelid
        JOIN pg_attribute parent ON parent.attrelid=fk.confrelid
             AND parent.attname=f.column_name AND parent.attnum=ANY(fk.confkey)
        JOIN pg_class src ON src.oid=fk.conrelid
        JOIN pg_namespace n ON n.oid=src.relnamespace
        LEFT JOIN pg_attribute child ON child.attrelid=fk.conrelid
              AND child.attnum=fk.conkey[1]
        WHERE fk.contype='f'
    LOOP
        IF cardinality(r.conkey)<>1 OR cardinality(r.confkey)<>1
           OR r.conparentid<>0 OR r.src_kind<>'r' OR r.src_partition
           OR r.src_schema<>'public' OR r.child_column IS NULL THEN
            RAISE EXCEPTION 'Unsupported foreign key % on %. Review it before migrating.',
                r.conname, r.conrelid::regclass;
        END IF;
        INSERT INTO pg_temp.score_erp_fk_backup
        VALUES (r.oid,r.conrelid,r.child_column,r.confrelid,r.parent_column,r.conname,
                r.fk_definition ||
                    CASE WHEN NOT r.convalidated AND r.fk_definition NOT ILIKE '%NOT VALID%'
                         THEN ' NOT VALID' ELSE '' END,
                r.fk_comment);
        INSERT INTO pg_temp.score_erp_fields(relid,column_name,is_master,is_mixed_actor)
        VALUES (r.conrelid,r.child_column,false,false)
        ON CONFLICT (relid,column_name) DO NOTHING;
    END LOOP;

    -- A foreign key referencing a non-master ERP column is an additional
    -- dependency. Stop before changing anything rather than rely on a cascade
    -- to rewrite a table not covered by this migration.
    SELECT format('%s.%I', fk.conrelid::regclass, fk.conname)
      INTO unknown_column
      FROM pg_constraint fk
      JOIN pg_temp.score_erp_fields f ON f.relid=fk.confrelid
      JOIN pg_attribute a ON a.attrelid=f.relid AND a.attname=f.column_name
                            AND a.attnum=ANY(fk.confkey)
      LEFT JOIN pg_temp.score_erp_fk_backup b ON b.fk_oid=fk.oid
     WHERE fk.contype='f' AND b.fk_oid IS NULL LIMIT 1;
    IF unknown_column IS NOT NULL THEN
        RAISE EXCEPTION 'Indirect ERP foreign key % needs schema review before migrating.',unknown_column;
    END IF;

    -- Fail closed on possible ERP columns from an unknown schema extension.
    -- Do not guess whether an unrelated table/column is an ERP reference.
    SELECT format('%I.%I.%I', n.nspname,c.relname,a.attname)
      INTO unknown_column
      FROM pg_class c JOIN pg_namespace n ON n.oid=c.relnamespace
      JOIN pg_attribute a ON a.attrelid=c.oid
      LEFT JOIN pg_temp.score_erp_fields f ON f.relid=c.oid AND f.column_name=a.attname
     WHERE n.nspname='public' AND c.relkind IN ('r','p')
       AND a.attnum>0 AND NOT a.attisdropped AND f.relid IS NULL
       AND lower(a.attname::text) IN (
           'guide_erp','guide_erp_id','old_guide_erp','new_guide_erp',
           'original_guide_erp','current_guide_erp','assigned_guide_erp',
           'final_guide_erp','guide_id','old_guide_id','new_guide_id')
     LIMIT 1;
    IF unknown_column IS NOT NULL THEN
        RAISE EXCEPTION 'Unmapped ERP column %. Review the live schema before migrating.', unknown_column;
    END IF;

    -- Prevent concurrent writers and DDL on all involved tables.
    FOR r IN
        SELECT DISTINCT c.oid,n.nspname,c.relname,c.relkind,c.relispartition
        FROM pg_temp.score_erp_fields f JOIN pg_class c ON c.oid=f.relid
        JOIN pg_namespace n ON n.oid=c.relnamespace
        ORDER BY c.oid
    LOOP
        IF r.relkind<>'r' OR r.relispartition OR EXISTS (SELECT 1 FROM pg_inherits WHERE inhrelid=r.oid OR inhparent=r.oid) THEN
            RAISE EXCEPTION 'Unsupported partitioned/inherited ERP table %.%',r.nspname,r.relname;
        END IF;
        tname := format('%I.%I',r.nspname,r.relname);
        EXECUTE format('LOCK TABLE %s IN ACCESS EXCLUSIVE MODE',tname);
        EXECUTE format('SELECT count(*) FROM %s',tname) INTO row_count_now;
        INSERT INTO pg_temp.score_erp_counts VALUES(r.oid,tname,row_count_now,NULL);
    END LOOP;

    -- The operator must pause writes. Detect a newly added or modified FK
    -- between catalogue discovery and lock acquisition rather than ignore it.
    IF EXISTS (
        SELECT 1 FROM pg_constraint fk
        JOIN pg_temp.score_erp_fields f ON f.is_master AND f.relid=fk.confrelid
        JOIN pg_attribute a ON a.attrelid=f.relid AND a.attname=f.column_name
                              AND a.attnum=ANY(fk.confkey)
        LEFT JOIN pg_temp.score_erp_fk_backup b ON b.fk_oid=fk.oid
        WHERE fk.contype='f' AND b.fk_oid IS NULL
    ) OR EXISTS (
        SELECT 1 FROM pg_temp.score_erp_fk_backup b
        LEFT JOIN pg_constraint fk ON fk.oid=b.fk_oid
        WHERE fk.oid IS NULL OR pg_get_constraintdef(fk.oid,false) <>
            regexp_replace(b.definition,' NOT VALID$','') AND pg_get_constraintdef(fk.oid,false) <> b.definition
    ) THEN
        RAISE EXCEPTION 'Foreign-key schema changed during migration discovery. Stop writes and retry.';
    END IF;

    -- Validate all stored ERP fields before changing any row.
    FOR r IN
        SELECT f.*, c.relname,n.nspname,a.atttypid,a.attgenerated
        FROM pg_temp.score_erp_fields f
        JOIN pg_class c ON c.oid=f.relid JOIN pg_namespace n ON n.oid=c.relnamespace
        JOIN pg_attribute a ON a.attrelid=f.relid AND a.attname=f.column_name
        ORDER BY f.relid,f.column_name
    LOOP
        tname := format('%I.%I',r.nspname,r.relname);
        IF r.atttypid NOT IN ('text'::regtype,'character varying'::regtype)
           OR r.attgenerated<>'' THEN
            RAISE EXCEPTION 'Unsupported ERP column type/generated column: %.%',tname,r.column_name;
        END IF;
        IF NOT r.is_mixed_actor THEN
            EXECUTE format(
                'SELECT count(*) FROM %s WHERE %I IS NOT NULL AND pg_temp.score_numeric_erp(%I::text) IS NULL',
                tname,r.column_name,r.column_name) INTO invalid_count;
            IF invalid_count>0 THEN
                RAISE EXCEPTION '% contains % nonnumeric/unrecognized ERP values in %. Nothing committed.',
                    tname,invalid_count,r.column_name;
            END IF;
        END IF;
        IF r.is_master THEN
            EXECUTE format(
                'SELECT count(*) FROM %s WHERE %I IS NULL OR pg_temp.score_numeric_erp(%I::text) = ''''',
                tname,r.column_name,r.column_name) INTO invalid_count;
            IF invalid_count>0 THEN
                RAISE EXCEPTION 'Blank master ERP IDs in %.%. Resolve them first.',tname,r.column_name;
            END IF;
            EXECUTE format(
                'SELECT count(*) FROM (SELECT pg_temp.score_numeric_erp(%I::text) AS normalized
                 FROM %s GROUP BY 1 HAVING count(*)>1) d',r.column_name,tname)
                INTO duplicates;
            IF duplicates>0 THEN
                RAISE EXCEPTION '% has % duplicate numeric ERP identities. No records merged or changed.',
                    tname,duplicates;
            END IF;
        END IF;
    END LOOP;

    -- Remove only the captured foreign keys within this transaction, because
    -- older versions use non-deferrable NO ACTION foreign keys.
    -- Other constraints and indexes remain in force. Unique conflicts abort.
    FOR r IN
        SELECT b.*,c.relname,n.nspname
        FROM pg_temp.score_erp_fk_backup b JOIN pg_class c ON c.oid=b.relid
        JOIN pg_namespace n ON n.oid=c.relnamespace ORDER BY b.relid,b.constraint_name
    LOOP
        tname := format('%I.%I',r.nspname,r.relname);
        EXECUTE format('ALTER TABLE %s DROP CONSTRAINT %I',tname,r.constraint_name);
    END LOOP;

    -- Update strictly the discovered ERP columns; no row deletes, no marks,
    -- project content, PDFs, reg numbers, or historical audit payloads rewritten.
    FOR r IN
        SELECT f.*,c.relname,n.nspname FROM pg_temp.score_erp_fields f
        JOIN pg_class c ON c.oid=f.relid JOIN pg_namespace n ON n.oid=c.relnamespace
        ORDER BY f.relid,f.column_name
    LOOP
        tname := format('%I.%I',r.nspname,r.relname);
        EXECUTE format(
            'UPDATE %s SET %I=pg_temp.score_numeric_erp(%I::text)
             WHERE pg_temp.score_numeric_erp(%I::text) IS NOT NULL
             AND %I::text IS DISTINCT FROM pg_temp.score_numeric_erp(%I::text)',
            tname,r.column_name,r.column_name,r.column_name,r.column_name,r.column_name);
        GET DIAGNOSTICS changed = ROW_COUNT;
        INSERT INTO pg_temp.score_erp_updates VALUES(tname,r.column_name,changed);
    END LOOP;

    -- Restore exact original FK definitions and comments; independently check
    -- that no orphan is present, even for an originally NOT VALID constraint.
    FOR r IN
        SELECT b.*,c.relname,n.nspname,p.relname AS parent_name,pn.nspname AS parent_schema
        FROM pg_temp.score_erp_fk_backup b
        JOIN pg_class c ON c.oid=b.relid JOIN pg_namespace n ON n.oid=c.relnamespace
        JOIN pg_class p ON p.oid=b.parent_relid JOIN pg_namespace pn ON pn.oid=p.relnamespace
        ORDER BY b.relid,b.constraint_name
    LOOP
        tname := format('%I.%I',r.nspname,r.relname);
        pname := format('%I.%I',r.parent_schema,r.parent_name);
        EXECUTE format(
            'SELECT count(*) FROM %s x LEFT JOIN %s y ON x.%I=y.%I
             WHERE x.%I IS NOT NULL AND y.%I IS NULL',
            tname,pname,r.column_name,r.parent_column,r.column_name,r.parent_column)
            INTO orphan_count;
        IF orphan_count>0 THEN
            RAISE EXCEPTION 'Foreign key % on % has % orphan rows; migration aborted.',
                r.constraint_name,tname,orphan_count;
        END IF;
        EXECUTE format('ALTER TABLE %s ADD CONSTRAINT %I %s',tname,r.constraint_name,r.definition);
        IF r.comment_text IS NOT NULL THEN
            EXECUTE format('COMMENT ON CONSTRAINT %I ON %s IS %L',
                           r.constraint_name,tname,r.comment_text);
        END IF;
    END LOOP;

    -- Prevent older deployments from writing prefixed values again. Preserve
    -- NULL/empty values in optional non-master columns; actors can be emails.
    FOR r IN
        SELECT f.*,c.relname,n.nspname FROM pg_temp.score_erp_fields f
        JOIN pg_class c ON c.oid=f.relid JOIN pg_namespace n ON n.oid=c.relnamespace
        WHERE NOT f.is_mixed_actor ORDER BY f.relid,f.column_name
    LOOP
        tname := format('%I.%I',r.nspname,r.relname);
        EXECUTE format(
            'SELECT count(*) FROM %s WHERE %I IS NOT NULL AND %I <> '''' AND %I !~ ''^[0-9]+$''',
            tname,r.column_name,r.column_name,r.column_name) INTO invalid_count;
        IF invalid_count>0 THEN
            RAISE EXCEPTION 'Post-migration validation failed for %.%.',tname,r.column_name;
        END IF;
        check_name := 'score_numeric_erp_' || substring(md5(r.column_name::text),1,16);
        IF NOT EXISTS (
            SELECT 1 FROM pg_constraint WHERE conrelid=r.relid AND conname=check_name
        ) THEN
            IF r.is_master THEN
                EXECUTE format(
                    'ALTER TABLE %s ADD CONSTRAINT %I CHECK (%I IS NOT NULL AND %I ~ ''^[0-9]+$'')',
                    tname,check_name,r.column_name,r.column_name);
            ELSE
                EXECUTE format(
                    'ALTER TABLE %s ADD CONSTRAINT %I CHECK (%I IS NULL OR %I = '''' OR %I ~ ''^[0-9]+$'')',
                    tname,check_name,r.column_name,r.column_name,r.column_name);
            END IF;
        END IF;
    END LOOP;

    -- Verify every affected table retains its row count.
    FOR r IN SELECT * FROM pg_temp.score_erp_counts ORDER BY relid LOOP
        EXECUTE format('SELECT count(*) FROM %s',r.table_name) INTO row_count_now;
        IF row_count_now<>r.rows_before THEN
            RAISE EXCEPTION 'Row count changed for %; migration rolled back.',r.table_name;
        END IF;
        UPDATE pg_temp.score_erp_counts SET rows_after=row_count_now WHERE relid=r.relid;
    END LOOP;
END;
$migration$;

-- Review all results. The transaction only commits if every check passed.
SELECT table_name, column_name, values_updated
FROM pg_temp.score_erp_updates ORDER BY table_name,column_name;
SELECT table_name,rows_before,rows_after
FROM pg_temp.score_erp_counts ORDER BY table_name;
SELECT count(*) AS total_faculty,
       count(*) FILTER (WHERE guide_erp ~ '^[0-9]+$') AS numeric_erp_count,
       count(*) FILTER (WHERE guide_erp !~ '^[0-9]+$') AS nonnumeric_erp_count
FROM public.guides;
COMMIT;
