-- STEP 2. Find the table inside each sheet and turn every row into the same shape.

-- A heading row is one where at least three cells are known headings.
CREATE TABLE heading_rows AS
SELECT c.file, c.sheet, c.row
FROM cells c
JOIN site_files f ON f.file = c.file
JOIN heading_words h ON h.key = c.key
GROUP BY c.file, c.sheet, c.row
HAVING count(DISTINCT h.field) >= 3;

-- What each column holds, read from the first heading row of the sheet.
CREATE TABLE columns_found AS
SELECT c.file, c.sheet, c.col, h.field
FROM (SELECT file, sheet, min(row) AS row FROM heading_rows GROUP BY file, sheet) first
JOIN cells c ON c.file = first.file AND c.sheet = first.sheet AND c.row = first.row
JOIN heading_words h ON h.key = c.key;

-- Turn cells back into rows, with the same column names for every site.
CREATE TABLE sheet_rows AS
WITH wide AS (
  SELECT c.file, c.sheet, c.row,
         max(CASE WHEN k.field = 'date'            THEN c.value END) AS date_raw,
         max(CASE WHEN k.field = 'supplier'        THEN c.value END) AS supplier_raw,
         max(CASE WHEN k.field = 'supplier'        THEN c.key   END) AS supplier_key,
         max(CASE WHEN k.field = 'category'        THEN c.value END) AS category_raw,
         max(CASE WHEN k.field = 'category'        THEN c.key   END) AS category_key,
         max(CASE WHEN k.field = 'invoice'         THEN c.value END) AS invoice_raw,
         max(CASE WHEN k.field = 'invoice'         THEN c.key   END) AS invoice_key,
         max(CASE WHEN k.field = 'description'     THEN c.value END) AS description,
         max(CASE WHEN k.field = 'amount'          THEN c.value END) AS amount_raw,
         max(CASE WHEN k.field = 'amount with gst' THEN c.value END) AS gst_amount_raw,
         max(CASE WHEN k.field = 'credit'          THEN c.value END) AS credit_raw,
         max(CASE WHEN c.key LIKE 'total%' OR c.key LIKE 'grandtotal%' THEN 1 ELSE 0 END) AS says_total,
         max(CASE WHEN c.key LIKE '%subtotal%' OR c.key LIKE 'week%total' THEN 1 ELSE 0 END) AS says_subtotal
  FROM cells c
  JOIN (SELECT file, sheet, min(row) AS row FROM heading_rows GROUP BY file, sheet) h
    ON h.file = c.file AND h.sheet = c.sheet AND c.row > h.row
  LEFT JOIN columns_found k ON k.file = c.file AND k.sheet = c.sheet AND k.col = c.col
  GROUP BY c.file, c.sheet, c.row
)
SELECT w.*,
       CASE
         WHEN r.row IS NOT NULL THEN 'repeated heading'
         -- An invoice number means a real cost, even if the text starts with "Total station hire".
         WHEN says_subtotal = 1 AND invoice_raw IS NULL THEN 'subtotal'
         WHEN says_total = 1    AND invoice_raw IS NULL THEN 'total'
         WHEN invoice_raw IS NULL AND coalesce(amount_raw, gst_amount_raw, credit_raw) IS NULL THEN 'note'
         ELSE 'cost'
       END AS kind
FROM wide w
LEFT JOIN heading_rows r ON r.file = w.file AND r.sheet = w.sheet AND r.row = w.row;

-- Dates arrive in three forms: real dates (the reader hands them over as 2026-11-03),
-- bare Excel day numbers (46329) and text (03/11/2026, 3.11.26, 3 Nov 26, 03-Nov-2026).
-- Text is read day first, as we write dates in Australia.
CREATE TABLE dates_read AS
WITH slashed AS (
  SELECT DISTINCT date_raw,
         replace(replace(replace(trim(date_raw), '.', '/'), '-', '/'), ' ', '/') AS t
  FROM sheet_rows WHERE kind = 'cost' AND typeof(date_raw) = 'text'
),
cut1 AS (SELECT date_raw, t, substr(t, 1, instr(t, '/') - 1) AS a, substr(t, instr(t, '/') + 1) AS rest FROM slashed),
cut2 AS (SELECT date_raw, t, a, substr(rest, 1, instr(rest, '/') - 1) AS b, substr(rest, instr(rest, '/') + 1) AS c FROM cut1),
parts AS (
  SELECT date_raw,
         CASE WHEN length(a) = 4 THEN a WHEN length(c) = 2 THEN '20' || c ELSE c END AS y,
         CASE WHEN b GLOB '[A-Za-z]*'
              THEN (instr('janfebmaraprmayjunjulaugsepoctnovdec', lower(substr(b, 1, 3))) + 2) / 3
              ELSE CAST(b AS INTEGER) END AS m,
         CASE WHEN length(a) = 4 THEN c ELSE a END AS d
  FROM cut2
),
built AS (SELECT date_raw, printf('%04d-%02d-%02d', y, m, d) AS iso FROM parts)
SELECT date_raw, CASE WHEN date(iso) = iso THEN iso END AS iso FROM built   -- 31 Nov is refused, not guessed
UNION ALL
SELECT DISTINCT date_raw, date('1899-12-30', '+' || CAST(date_raw AS INTEGER) || ' days')
FROM sheet_rows WHERE kind = 'cost' AND typeof(date_raw) IN ('integer', 'real');

-- Amounts arrive as numbers or as text such as "$1,234.50 " or "(1,250.00)" for a credit.
CREATE TABLE amounts_read AS
WITH every_amount AS (
  SELECT amount_raw AS raw FROM sheet_rows UNION SELECT gst_amount_raw FROM sheet_rows UNION SELECT credit_raw FROM sheet_rows
),
stripped AS (
  SELECT raw, replace(replace(replace(replace(replace(replace(replace(
         raw, '$', ''), ',', ''), ' ', ''), char(160), ''), '(', ''), ')', ''), '-', '') AS t
  FROM every_amount WHERE raw IS NOT NULL
)
SELECT raw,
       CASE WHEN typeof(raw) IN ('integer', 'real') THEN raw
            WHEN t GLOB '*[0-9]*' AND t NOT GLOB '*[^0-9.]*'
            THEN CAST(t AS REAL) * CASE WHEN raw LIKE '%(%' OR raw LIKE '%-%' THEN -1 ELSE 1 END
       END AS amount
FROM stripped;

-- One clean row per cost line. Money is held in whole cents so sums are exact.
-- typed_cents is the figure as the site typed it, kept for checking the site's own total.
CREATE TABLE costs AS
WITH money AS (
  SELECT r.*,
         CASE WHEN a.amount IS NULL AND g.amount IS NULL AND c.amount IS NULL THEN NULL
              ELSE CAST(round((coalesce(a.amount, g.amount, 0) - coalesce(c.amount, 0)) * 100) AS INTEGER)
         END AS typed_cents,
         gst_amount_raw IS NOT NULL AS has_gst
  FROM sheet_rows r
  LEFT JOIN amounts_read a ON a.raw = r.amount_raw
  LEFT JOIN amounts_read g ON g.raw = r.gst_amount_raw
  LEFT JOIN amounts_read c ON c.raw = r.credit_raw
  WHERE r.kind = 'cost'
)
SELECT row_number() OVER (ORDER BY f.month, f.job, m.file, m.sheet, m.row) AS id,
       f.month, f.job, f.site, m.file, m.sheet, m.row,
       d.iso AS date,
       coalesce(s.supplier, trim(m.supplier_raw)) AS supplier,
       s.supplier IS NOT NULL AS supplier_known,
       coalesce(cw.category, tab.category) AS category,
       m.invoice_key,
       upper(trim(m.invoice_raw)) AS invoice,
       trim(m.description) AS description,
       CASE WHEN m.has_gst THEN CAST(round(m.typed_cents / (1 + (SELECT value FROM rules WHERE rule = 'GST rate'))) AS INTEGER)
            ELSE m.typed_cents END AS cents,
       m.typed_cents, m.has_gst,
       m.date_raw, m.supplier_raw, m.category_raw,
       coalesce(m.amount_raw, m.gst_amount_raw, m.credit_raw) AS amount_raw
FROM money m
JOIN site_files f ON f.file = m.file
LEFT JOIN dates_read d      ON d.date_raw = m.date_raw
LEFT JOIN supplier_words s  ON s.key = m.supplier_key
LEFT JOIN category_words cw ON cw.key = m.category_key
-- One site keeps a tab per category and has no category column, so use the tab name.
LEFT JOIN category_words tab ON m.category_raw IS NULL
      AND tab.key = (SELECT replace(replace(replace(lower(m.sheet), ' ', ''), '''', ''), '/', ''))
      AND NOT EXISTS (SELECT 1 FROM columns_found k WHERE k.file = m.file AND k.sheet = m.sheet AND k.field = 'category');
