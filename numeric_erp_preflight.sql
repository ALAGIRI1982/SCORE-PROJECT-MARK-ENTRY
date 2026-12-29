-- READ ONLY: inspect faculty IDs before running numeric_erp_migration.sql.
-- This query creates, alters, updates or deletes no records.
WITH normalized AS (
    SELECT guide_erp,
           CASE WHEN btrim(guide_erp) ~* '^(ERP([[:space:]_-]*(ID|NO[.]?))?[[:space:]:#_-]*|ID[[:space:]:#_-]*)?[0-9]+([.]0+)?$'
                THEN regexp_replace(
                      regexp_replace(btrim(guide_erp),
                         '^(ERP([[:space:]_-]*(ID|NO[.]?))?[[:space:]:#_-]*|ID[[:space:]:#_-]*)', '', 'i'),
                      '[.]0+$', '')
           END AS numeric_id
    FROM public.guides
), duplicate_ids AS (
    SELECT numeric_id FROM normalized
    WHERE numeric_id IS NOT NULL
    GROUP BY numeric_id HAVING count(*) > 1
)
SELECT count(*) AS total_faculty,
       count(*) FILTER (WHERE guide_erp ~ '^[0-9]+$') AS already_numeric,
       count(*) FILTER (WHERE numeric_id IS NOT NULL AND guide_erp IS DISTINCT FROM numeric_id) AS to_convert,
       count(*) FILTER (WHERE numeric_id IS NULL) AS invalid_or_blank,
       (SELECT count(*) FROM duplicate_ids) AS duplicate_numeric_ids
FROM normalized;
