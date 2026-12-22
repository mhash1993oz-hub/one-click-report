// Written by build_web.py from the input and sql folders. Do not edit by hand.
const FILES = [
 {
  "name": "Settings.xlsx",
  "path": "data/00.xlsx"
 },
 {
  "name": "Budget FY27.xlsx",
  "path": "data/01.xlsx"
 },
 {
  "name": "2026-07/Banksia Subdiv Jul (updated).xlsx",
  "path": "data/02.xlsx"
 },
 {
  "name": "2026-07/Jarrah Bridge costs Jul 26.xlsx",
  "path": "data/03.xlsx"
 },
 {
  "name": "2026-07/KARRI_HR_2026-07 v2 FINAL.xlsx",
  "path": "data/04.xlsx"
 },
 {
  "name": "2026-07/Tuart drainage - July.xlsx",
  "path": "data/05.xlsx"
 },
 {
  "name": "2026-07/Wandoo EW cost sheet 07-26.xlsx",
  "path": "data/06.xlsx"
 },
 {
  "name": "2026-07/marri rail jul.xlsx",
  "path": "data/07.xlsx"
 },
 {
  "name": "2026-08/Banksia Subdiv Aug (updated).xlsx",
  "path": "data/08.xlsx"
 },
 {
  "name": "2026-08/Jarrah Bridge costs Aug 26.xlsx",
  "path": "data/09.xlsx"
 },
 {
  "name": "2026-08/KARRI_HR_2026-08 v2 FINAL.xlsx",
  "path": "data/10.xlsx"
 },
 {
  "name": "2026-08/Tuart drainage - August.xlsx",
  "path": "data/11.xlsx"
 },
 {
  "name": "2026-08/Wandoo EW cost sheet 08-26.xlsx",
  "path": "data/12.xlsx"
 },
 {
  "name": "2026-08/marri rail aug.xlsx",
  "path": "data/13.xlsx"
 },
 {
  "name": "2026-09/Banksia Subdiv Sep (updated).xlsx",
  "path": "data/14.xlsx"
 },
 {
  "name": "2026-09/Jarrah Bridge costs Sep 26.xlsx",
  "path": "data/15.xlsx"
 },
 {
  "name": "2026-09/KARRI_HR_2026-09 v2 FINAL.xlsx",
  "path": "data/16.xlsx"
 },
 {
  "name": "2026-09/Tuart drainage - September.xlsx",
  "path": "data/17.xlsx"
 },
 {
  "name": "2026-09/Wandoo EW cost sheet 09-26.xlsx",
  "path": "data/18.xlsx"
 },
 {
  "name": "2026-09/marri rail sep.xlsx",
  "path": "data/19.xlsx"
 },
 {
  "name": "2026-10/Banksia Subdiv Oct (updated).xlsx",
  "path": "data/20.xlsx"
 },
 {
  "name": "2026-10/Jarrah Bridge costs Oct 26.xlsx",
  "path": "data/21.xlsx"
 },
 {
  "name": "2026-10/KARRI_HR_2026-10 v2 FINAL.xlsx",
  "path": "data/22.xlsx"
 },
 {
  "name": "2026-10/Tuart drainage - October.xlsx",
  "path": "data/23.xlsx"
 },
 {
  "name": "2026-10/Wandoo EW cost sheet 10-26.xlsx",
  "path": "data/24.xlsx"
 },
 {
  "name": "2026-10/marri rail oct.xlsx",
  "path": "data/25.xlsx"
 },
 {
  "name": "2026-11/Banksia Subdiv Nov (updated).xlsx",
  "path": "data/26.xlsx"
 },
 {
  "name": "2026-11/Jarrah Bridge costs Nov 26.xlsx",
  "path": "data/27.xlsx"
 },
 {
  "name": "2026-11/KARRI_HR_2026-11 v2 FINAL.xlsx",
  "path": "data/28.xlsx"
 },
 {
  "name": "2026-11/Tuart drainage - November.xlsx",
  "path": "data/29.xlsx"
 },
 {
  "name": "2026-11/Wandoo EW cost sheet 11-26.xlsx",
  "path": "data/30.xlsx"
 },
 {
  "name": "2026-11/marri rail nov.xlsx",
  "path": "data/31.xlsx"
 }
];
const STEPS = [
 {
  "name": "1_read_settings.sql",
  "sql": "-- STEP 1. Tidy the raw cells and load the settings, the budget and the file list.\n--\n-- The reader has already put every non empty cell of every workbook into one table:\n--   raw_cells(file, sheet, row, col, value)     row and col count from 1\n-- and the month being reported into:\n--   run(report_month)                           for example 2026-11\n\n-- \"key\" is the text with capitals, spaces and punctuation taken out, so that\n-- \"Inv No.\", \"INV NO\" and \"inv  no\" all become \"invno\" and can be matched.\nCREATE TABLE cells AS\nSELECT file, sheet, row, col, value,\n       replace(replace(replace(replace(replace(replace(replace(replace(\n         lower(CAST(value AS TEXT)),\n         char(160), ''), ' ', ''), '.', ''), ',', ''), '''', ''), '-', ''), '/', ''), '&', 'and') AS key\nFROM raw_cells\nWHERE trim(replace(CAST(value AS TEXT), char(160), ' ')) <> '';\n\nCREATE INDEX cells_place ON cells (file, sheet, row, col);\n\n-- Settings.xlsx: one sheet per list, headings in row 1.\nCREATE TABLE sites AS\nSELECT max(CASE WHEN col = 1 THEN value END) AS job,\n       max(CASE WHEN col = 2 THEN value END) AS site,\n       max(CASE WHEN col = 3 THEN key END)   AS file_word\nFROM cells WHERE file = 'Settings.xlsx' AND sheet = 'Sites' AND row > 1\nGROUP BY row;\n\nCREATE TABLE heading_words AS\nSELECT max(CASE WHEN col = 1 THEN key END)   AS key,\n       max(CASE WHEN col = 2 THEN value END) AS field\nFROM cells WHERE file = 'Settings.xlsx' AND sheet = 'Column headings' AND row > 1\nGROUP BY row;\n\nCREATE TABLE category_words AS\nSELECT DISTINCT max(CASE WHEN col = 1 THEN key END) AS key,\n       max(CASE WHEN col = 2 THEN value END)        AS category\nFROM cells WHERE file = 'Settings.xlsx' AND sheet = 'Categories' AND row > 1\nGROUP BY row;\n\nCREATE TABLE supplier_words AS\nSELECT DISTINCT max(CASE WHEN col = 1 THEN key END) AS key,\n       max(CASE WHEN col = 2 THEN value END)        AS supplier\nFROM cells WHERE file = 'Settings.xlsx' AND sheet = 'Suppliers' AND row > 1\nGROUP BY row;\n\nCREATE TABLE rules AS\nSELECT max(CASE WHEN col = 1 THEN value END) AS rule,\n       max(CASE WHEN col = 2 THEN value END) AS value\nFROM cells WHERE file = 'Settings.xlsx' AND sheet = 'Rules' AND row > 1\nGROUP BY row;\n\n-- Budget FY27.xlsx is wide (one column per month). Turn it into one row per site,\n-- category and month. The headings are \"Jul 26\", \"Aug 26\" and so on.\nCREATE TABLE budget AS\nWITH months AS (\n  SELECT col, '20' || substr(value, 5, 2) || '-' ||\n         printf('%02d', (instr('janfebmaraprmayjunjulaugsepoctnovdec', lower(substr(value, 1, 3))) + 2) / 3) AS month\n  FROM cells WHERE file LIKE 'Budget%' AND row = 3 AND col > 3\n)\nSELECT j.value AS job, c.value AS category, m.month, CAST(round(b.value * 100) AS INTEGER) AS cents\nFROM cells b\nJOIN months m ON m.col = b.col\nJOIN cells j  ON j.file = b.file AND j.row = b.row AND j.col = 1\nJOIN cells c  ON c.file = b.file AND c.row = b.row AND c.col = 3\nWHERE b.file LIKE 'Budget%' AND b.row > 3;\n\n-- Which site and month does each file belong to? The month comes from the folder\n-- name, the site from the word in the file name.\nCREATE TABLE site_files AS\nSELECT f.file, substr(f.file, 1, 7) AS month, s.job, s.site\nFROM (SELECT DISTINCT file FROM cells WHERE file GLOB '[0-9][0-9][0-9][0-9]-[0-9][0-9]/*') f\nLEFT JOIN sites s ON instr(lower(f.file), s.file_word) > 0;\n"
 },
 {
  "name": "2_clean_rows.sql",
  "sql": "-- STEP 2. Find the table inside each sheet and turn every row into the same shape.\n\n-- A heading row is one where at least three cells are known headings.\nCREATE TABLE heading_rows AS\nSELECT c.file, c.sheet, c.row\nFROM cells c\nJOIN site_files f ON f.file = c.file\nJOIN heading_words h ON h.key = c.key\nGROUP BY c.file, c.sheet, c.row\nHAVING count(DISTINCT h.field) >= 3;\n\n-- What each column holds, read from the first heading row of the sheet.\nCREATE TABLE columns_found AS\nSELECT c.file, c.sheet, c.col, h.field\nFROM (SELECT file, sheet, min(row) AS row FROM heading_rows GROUP BY file, sheet) first\nJOIN cells c ON c.file = first.file AND c.sheet = first.sheet AND c.row = first.row\nJOIN heading_words h ON h.key = c.key;\n\n-- Turn cells back into rows, with the same column names for every site.\nCREATE TABLE sheet_rows AS\nWITH wide AS (\n  SELECT c.file, c.sheet, c.row,\n         max(CASE WHEN k.field = 'date'            THEN c.value END) AS date_raw,\n         max(CASE WHEN k.field = 'supplier'        THEN c.value END) AS supplier_raw,\n         max(CASE WHEN k.field = 'supplier'        THEN c.key   END) AS supplier_key,\n         max(CASE WHEN k.field = 'category'        THEN c.value END) AS category_raw,\n         max(CASE WHEN k.field = 'category'        THEN c.key   END) AS category_key,\n         max(CASE WHEN k.field = 'invoice'         THEN c.value END) AS invoice_raw,\n         max(CASE WHEN k.field = 'invoice'         THEN c.key   END) AS invoice_key,\n         max(CASE WHEN k.field = 'description'     THEN c.value END) AS description,\n         max(CASE WHEN k.field = 'amount'          THEN c.value END) AS amount_raw,\n         max(CASE WHEN k.field = 'amount with gst' THEN c.value END) AS gst_amount_raw,\n         max(CASE WHEN k.field = 'credit'          THEN c.value END) AS credit_raw,\n         max(CASE WHEN c.key LIKE 'total%' OR c.key LIKE 'grandtotal%' THEN 1 ELSE 0 END) AS says_total,\n         max(CASE WHEN c.key LIKE '%subtotal%' OR c.key LIKE 'week%total' THEN 1 ELSE 0 END) AS says_subtotal\n  FROM cells c\n  JOIN (SELECT file, sheet, min(row) AS row FROM heading_rows GROUP BY file, sheet) h\n    ON h.file = c.file AND h.sheet = c.sheet AND c.row > h.row\n  LEFT JOIN columns_found k ON k.file = c.file AND k.sheet = c.sheet AND k.col = c.col\n  GROUP BY c.file, c.sheet, c.row\n)\nSELECT w.*,\n       CASE\n         WHEN r.row IS NOT NULL THEN 'repeated heading'\n         -- An invoice number means a real cost, even if the text starts with \"Total station hire\".\n         WHEN says_subtotal = 1 AND invoice_raw IS NULL THEN 'subtotal'\n         WHEN says_total = 1    AND invoice_raw IS NULL THEN 'total'\n         WHEN invoice_raw IS NULL AND coalesce(amount_raw, gst_amount_raw, credit_raw) IS NULL THEN 'note'\n         ELSE 'cost'\n       END AS kind\nFROM wide w\nLEFT JOIN heading_rows r ON r.file = w.file AND r.sheet = w.sheet AND r.row = w.row;\n\n-- Dates arrive in three forms: real dates (the reader hands them over as 2026-11-03),\n-- bare Excel day numbers (46329) and text (03/11/2026, 3.11.26, 3 Nov 26, 03-Nov-2026).\n-- Text is read day first, as we write dates in Australia.\nCREATE TABLE dates_read AS\nWITH slashed AS (\n  SELECT DISTINCT date_raw,\n         replace(replace(replace(trim(date_raw), '.', '/'), '-', '/'), ' ', '/') AS t\n  FROM sheet_rows WHERE kind = 'cost' AND typeof(date_raw) = 'text'\n),\ncut1 AS (SELECT date_raw, t, substr(t, 1, instr(t, '/') - 1) AS a, substr(t, instr(t, '/') + 1) AS rest FROM slashed),\ncut2 AS (SELECT date_raw, t, a, substr(rest, 1, instr(rest, '/') - 1) AS b, substr(rest, instr(rest, '/') + 1) AS c FROM cut1),\nparts AS (\n  SELECT date_raw,\n         CASE WHEN length(a) = 4 THEN a WHEN length(c) = 2 THEN '20' || c ELSE c END AS y,\n         CASE WHEN b GLOB '[A-Za-z]*'\n              THEN (instr('janfebmaraprmayjunjulaugsepoctnovdec', lower(substr(b, 1, 3))) + 2) / 3\n              ELSE CAST(b AS INTEGER) END AS m,\n         CASE WHEN length(a) = 4 THEN c ELSE a END AS d\n  FROM cut2\n),\nbuilt AS (SELECT date_raw, printf('%04d-%02d-%02d', y, m, d) AS iso FROM parts)\nSELECT date_raw, CASE WHEN date(iso) = iso THEN iso END AS iso FROM built   -- 31 Nov is refused, not guessed\nUNION ALL\nSELECT DISTINCT date_raw, date('1899-12-30', '+' || CAST(date_raw AS INTEGER) || ' days')\nFROM sheet_rows WHERE kind = 'cost' AND typeof(date_raw) IN ('integer', 'real');\n\n-- Amounts arrive as numbers or as text such as \"$1,234.50 \" or \"(1,250.00)\" for a credit.\nCREATE TABLE amounts_read AS\nWITH every_amount AS (\n  SELECT amount_raw AS raw FROM sheet_rows UNION SELECT gst_amount_raw FROM sheet_rows UNION SELECT credit_raw FROM sheet_rows\n),\nstripped AS (\n  SELECT raw, replace(replace(replace(replace(replace(replace(replace(\n         raw, '$', ''), ',', ''), ' ', ''), char(160), ''), '(', ''), ')', ''), '-', '') AS t\n  FROM every_amount WHERE raw IS NOT NULL\n)\nSELECT raw,\n       CASE WHEN typeof(raw) IN ('integer', 'real') THEN raw\n            WHEN t GLOB '*[0-9]*' AND t NOT GLOB '*[^0-9.]*'\n            THEN CAST(t AS REAL) * CASE WHEN raw LIKE '%(%' OR raw LIKE '%-%' THEN -1 ELSE 1 END\n       END AS amount\nFROM stripped;\n\n-- One clean row per cost line. Money is held in whole cents so sums are exact.\n-- typed_cents is the figure as the site typed it, kept for checking the site's own total.\nCREATE TABLE costs AS\nWITH money AS (\n  SELECT r.*,\n         CASE WHEN a.amount IS NULL AND g.amount IS NULL AND c.amount IS NULL THEN NULL\n              ELSE CAST(round((coalesce(a.amount, g.amount, 0) - coalesce(c.amount, 0)) * 100) AS INTEGER)\n         END AS typed_cents,\n         gst_amount_raw IS NOT NULL AS has_gst\n  FROM sheet_rows r\n  LEFT JOIN amounts_read a ON a.raw = r.amount_raw\n  LEFT JOIN amounts_read g ON g.raw = r.gst_amount_raw\n  LEFT JOIN amounts_read c ON c.raw = r.credit_raw\n  WHERE r.kind = 'cost'\n)\nSELECT row_number() OVER (ORDER BY f.month, f.job, m.file, m.sheet, m.row) AS id,\n       f.month, f.job, f.site, m.file, m.sheet, m.row,\n       d.iso AS date,\n       coalesce(s.supplier, trim(m.supplier_raw)) AS supplier,\n       s.supplier IS NOT NULL AS supplier_known,\n       coalesce(cw.category, tab.category) AS category,\n       m.invoice_key,\n       upper(trim(m.invoice_raw)) AS invoice,\n       trim(m.description) AS description,\n       CASE WHEN m.has_gst THEN CAST(round(m.typed_cents / (1 + (SELECT value FROM rules WHERE rule = 'GST rate'))) AS INTEGER)\n            ELSE m.typed_cents END AS cents,\n       m.typed_cents, m.has_gst,\n       m.date_raw, m.supplier_raw, m.category_raw,\n       coalesce(m.amount_raw, m.gst_amount_raw, m.credit_raw) AS amount_raw\nFROM money m\nJOIN site_files f ON f.file = m.file\nLEFT JOIN dates_read d      ON d.date_raw = m.date_raw\nLEFT JOIN supplier_words s  ON s.key = m.supplier_key\nLEFT JOIN category_words cw ON cw.key = m.category_key\n-- One site keeps a tab per category and has no category column, so use the tab name.\nLEFT JOIN category_words tab ON m.category_raw IS NULL\n      AND tab.key = (SELECT replace(replace(replace(lower(m.sheet), ' ', ''), '''', ''), '/', ''))\n      AND NOT EXISTS (SELECT 1 FROM columns_found k WHERE k.file = m.file AND k.sheet = m.sheet AND k.field = 'category');\n"
 },
 {
  "name": "3_check_rows.sql",
  "sql": "-- STEP 3. Decide what happens to every row, and prove nothing was lost.\n-- Only certain fixes are automatic. Anything needing judgement goes to a person.\n\nCREATE TABLE judged AS\nWITH reasons AS (\n  SELECT c.*,\n         CASE\n           WHEN cents IS NULL                 THEN 'No amount'\n           WHEN date IS NULL                  THEN 'Date cannot be read'\n           WHEN substr(date, 1, 7) <> month   THEN 'Date is outside the month'\n           WHEN category IS NULL              THEN 'No category'\n         END AS problem\n  FROM costs c\n),\nnumbered AS (\n  -- The same site, supplier, invoice, description and amount is the same line typed twice.\n  SELECT r.*, row_number() OVER (\n           PARTITION BY job, supplier, invoice_key, lower(description), cents, problem IS NULL\n           ORDER BY month, id) AS copy\n  FROM reasons r\n)\nSELECT n.*,\n       CASE WHEN problem IS NOT NULL THEN 'held'\n            WHEN copy > 1 AND invoice_key IS NOT NULL THEN 'duplicate'\n            ELSE 'included' END AS status\nFROM numbered n;\n\nCREATE INDEX judged_status ON judged (status, month, job, category);\n\n-- The usual (median, the middle one) size of a cost for each supplier at each site.\nCREATE TABLE usual_size AS\nWITH ranked AS (\n  SELECT job, supplier, cents,\n         row_number() OVER (PARTITION BY job, supplier ORDER BY cents) AS place,\n         count(*)     OVER (PARTITION BY job, supplier) AS n\n  FROM judged WHERE status = 'included' AND cents > 0\n)\nSELECT job, supplier, avg(cents) AS cents, max(n) AS n\nFROM ranked WHERE place IN ((n + 1) / 2, (n + 2) / 2)\nGROUP BY job, supplier;\n\n-- The category each supplier is normally filed under, offered as a suggestion.\nCREATE TABLE usual_category AS\nSELECT supplier, category FROM (\n  SELECT supplier, category, row_number() OVER (PARTITION BY supplier ORDER BY count(*) DESC) AS place\n  FROM judged WHERE status = 'included' GROUP BY supplier, category)\nWHERE place = 1;\n\n-- The list for a person to look at. \"Left out\" rows are not in the totals. \"Counted\" rows are.\nCREATE TABLE to_check AS\nSELECT j.id, j.month, j.job, j.site, 'Left out' AS in_total, j.problem AS question,\n       CASE j.problem\n         WHEN 'No category' THEN 'This supplier is usually ' || u.category\n         WHEN 'No amount' THEN coalesce('The file says \"' || j.amount_raw || '\"', 'The cell is empty')\n         WHEN 'Date cannot be read' THEN coalesce('The file says \"' || j.date_raw || '\"', 'The cell is empty')\n         ELSE 'Dated ' || CAST(substr(j.date, 9, 2) AS INTEGER) || '/' || CAST(substr(j.date, 6, 2) AS INTEGER) || '/' || substr(j.date, 1, 4)\n       END AS detail,\n       j.supplier, j.invoice, j.cents, j.file, j.sheet, j.row\nFROM judged j LEFT JOIN usual_category u ON u.supplier = j.supplier\nWHERE j.status = 'held'\nUNION ALL\nSELECT j.id, j.month, j.job, j.site, 'Counted', 'Same invoice at two sites',\n       'Also charged to ' || o.site, j.supplier, j.invoice, j.cents, j.file, j.sheet, j.row\nFROM judged j\nJOIN judged o ON o.invoice_key = j.invoice_key AND o.supplier = j.supplier AND o.job <> j.job\n             AND o.cents = j.cents AND o.status = 'included'\nWHERE j.status = 'included'\nUNION ALL\nSELECT j.id, j.month, j.job, j.site, 'Counted', 'Much larger than usual',\n       'About ' || CAST(round(j.cents / u.cents) AS INTEGER) || ' times the usual $' || printf('%,d', CAST(round(u.cents / 100) AS INTEGER)),\n       j.supplier, j.invoice, j.cents, j.file, j.sheet, j.row\nFROM judged j JOIN usual_size u ON u.job = j.job AND u.supplier = j.supplier\nWHERE j.status = 'included' AND u.n >= 5\n  AND j.cents > u.cents * (SELECT value FROM rules WHERE rule LIKE 'Flag a cost%')\nUNION ALL\nSELECT j.id, j.month, j.job, j.site, 'Counted', 'New supplier name', 'Add it to Settings.xlsx if it is right',\n       j.supplier, j.invoice, j.cents, j.file, j.sheet, j.row\nFROM judged j WHERE j.status = 'included' AND j.supplier_known = 0;\n\n-- One line per expected file: is it there, is every row accounted for, and does our\n-- sum of what the site typed match the total the site wrote at the bottom?\nCREATE TABLE file_checks AS\nWITH months AS (SELECT DISTINCT month FROM site_files),\nstated AS (\n  SELECT r.file, CAST(round(sum(coalesce(a.amount, g.amount, 0) - coalesce(c.amount, 0)) * 100) AS INTEGER) AS cents\n  FROM sheet_rows r\n  LEFT JOIN amounts_read a ON a.raw = r.amount_raw\n  LEFT JOIN amounts_read g ON g.raw = r.gst_amount_raw\n  LEFT JOIN amounts_read c ON c.raw = r.credit_raw\n  WHERE r.kind = 'total' GROUP BY r.file\n),\ncounted AS (\n  SELECT file, count(*) AS rows_read,\n         sum(status = 'included') AS rows_included, sum(status = 'duplicate') AS rows_duplicate, sum(status = 'held') AS rows_held,\n         sum(coalesce(typed_cents, 0)) AS typed_cents,\n         sum(CASE WHEN status = 'included' THEN cents ELSE 0 END) AS included_cents\n  FROM judged GROUP BY file\n)\nSELECT m.month, s.job, s.site, f.file, c.rows_read, c.rows_included, c.rows_duplicate, c.rows_held,\n       t.cents AS stated_cents, c.typed_cents, c.typed_cents - t.cents AS gap_cents, c.included_cents,\n       CASE WHEN f.file IS NULL THEN 'File missing'\n            WHEN c.file IS NULL THEN 'No cost rows found'\n            WHEN t.cents IS NULL THEN 'Site gave no total'\n            WHEN c.typed_cents = t.cents THEN 'Agrees'\n            ELSE 'Site total is wrong' END AS result\nFROM months m CROSS JOIN sites s\nLEFT JOIN site_files f ON f.month = m.month AND f.job = s.job\nLEFT JOIN counted c ON c.file = f.file\nLEFT JOIN stated t ON t.file = f.file;\n"
 },
 {
  "name": "4_build_report.sql",
  "sql": "-- STEP 4. The figures the report shows, for the month in run(report_month).\n\nCREATE VIEW report_months AS   -- financial year to date\nSELECT DISTINCT b.month FROM budget b, run\nWHERE b.month <= run.report_month\n  AND b.month >= (SELECT CASE WHEN CAST(substr(report_month, 6, 2) AS INTEGER) >= value\n                              THEN substr(report_month, 1, 4) ELSE substr(report_month, 1, 4) - 1 END\n                         || '-' || printf('%02d', value)\n                  FROM run, rules WHERE rule LIKE 'Financial year%');\n\nCREATE TABLE month_costs AS   -- actual against budget, one row per month, site and category\nSELECT b.month, b.job, s.site, b.category, b.cents AS budget,\n       coalesce((SELECT sum(j.cents) FROM judged j\n                 WHERE j.status = 'included' AND j.month = b.month AND j.job = b.job AND j.category = b.category), 0) AS actual\nFROM budget b JOIN sites s ON s.job = b.job\nWHERE b.month IN (SELECT month FROM report_months);\n\nCREATE VIEW by_site AS\nSELECT job, site,\n       sum(CASE WHEN month = report_month THEN budget END) AS budget,\n       sum(CASE WHEN month = report_month THEN actual END) AS actual,\n       sum(CASE WHEN month = report_month THEN actual - budget END) AS over,\n       sum(budget) AS budget_ytd, sum(actual) AS actual_ytd, sum(actual - budget) AS over_ytd\nFROM month_costs, run GROUP BY job, site;\n\nCREATE VIEW by_site_category AS\nSELECT job, site, category, budget, actual, actual - budget AS over\nFROM month_costs, run WHERE month = report_month;\n\nCREATE VIEW by_month AS\nSELECT month, sum(budget) AS budget, sum(actual) AS actual FROM month_costs GROUP BY month;\n\nCREATE VIEW by_supplier AS\nSELECT supplier, count(*) AS lines, sum(cents) AS cents\nFROM judged, run WHERE status = 'included' AND month = report_month\nGROUP BY supplier ORDER BY cents DESC;\n\n-- What was fixed, counted. scope is 'month' (the report month) or 'all' (every file read).\nCREATE VIEW fixes AS\nWITH scoped AS (\n  SELECT 'all' AS scope, month FROM (SELECT DISTINCT month FROM site_files)\n  UNION ALL SELECT 'month', report_month FROM run\n)\nSELECT scope, 1 AS place, 'Dates typed as text or numbers, turned into real dates' AS fix,\n       sum(date IS NOT NULL AND (typeof(date_raw) <> 'text' OR date_raw <> date)) AS n\nFROM scoped JOIN judged USING (month) GROUP BY scope\nUNION ALL SELECT scope, 2, 'Supplier names spelled another way, matched to one name', sum(supplier_known AND supplier_raw <> supplier)\nFROM scoped JOIN judged USING (month) GROUP BY scope\nUNION ALL SELECT scope, 3, 'Cost categories typed another way, matched to one list', sum(category IS NOT NULL AND coalesce(category_raw, sheet) <> category)\nFROM scoped JOIN judged USING (month) GROUP BY scope\nUNION ALL SELECT scope, 4, 'Amounts typed as text, turned into numbers', sum(cents IS NOT NULL AND typeof(amount_raw) = 'text')\nFROM scoped JOIN judged USING (month) GROUP BY scope\nUNION ALL SELECT scope, 5, 'Amounts with GST in them, GST taken out', sum(cents IS NOT NULL AND has_gst)\nFROM scoped JOIN judged USING (month) GROUP BY scope\nUNION ALL SELECT scope, 6, 'Lines typed in twice, second copy removed', sum(status = 'duplicate')\nFROM scoped JOIN judged USING (month) GROUP BY scope\nUNION ALL SELECT scope, 7, 'Total, subtotal, note and repeated heading rows skipped', count(*)\nFROM scoped JOIN site_files USING (month) JOIN sheet_rows USING (file) WHERE kind <> 'cost' GROUP BY scope;\n\nCREATE VIEW headline_figures AS\nWITH t AS (SELECT sum(budget) AS budget, sum(actual) AS actual, sum(over) AS over,\n                  sum(budget_ytd) AS budget_ytd, sum(actual_ytd) AS actual_ytd, sum(over_ytd) AS over_ytd FROM by_site),\nworst AS (SELECT site, over, job FROM by_site ORDER BY over DESC LIMIT 1),\nwhy AS (SELECT category, over FROM by_site_category WHERE job = (SELECT job FROM worst) ORDER BY over DESC LIMIT 1),\nwaiting AS (SELECT count(*) AS held_rows, count(*) - count(cents) AS held_no_amount, coalesce(sum(cents), 0) AS held_cents\n            FROM judged, run WHERE month = report_month AND status = 'held')\nSELECT report_month, t.*, worst.job AS worst_job, worst.site AS worst_site, worst.over AS worst_over,\n       why.category AS worst_category, why.over AS worst_category_over, waiting.*,\n       (SELECT count(DISTINCT id) FROM to_check c WHERE c.month = report_month) AS rows_to_check,\n       (SELECT count(*) FROM judged j WHERE j.month = report_month) AS rows_read,\n       (SELECT count(*) FROM site_files f WHERE f.month = report_month) AS files_read\nFROM run, t, worst, why, waiting;\n\n-- The finding in words, written from the figures. Left out rows are always named beside the total.\nCREATE VIEW headline AS\nSELECT h.*,\n  'Cost is $' || printf('%,d', CAST(round(abs(over) / 100.0) AS INTEGER)) || CASE WHEN over > 0 THEN ' over' ELSE ' under' END || ' budget'\n  || CASE WHEN held_rows = 0 THEN '.' ELSE\n       ', before ' || held_rows || ' left out row' || CASE WHEN held_rows = 1 THEN '' ELSE 's' END\n       || ' worth $' || printf('%,d', CAST(round(held_cents / 100.0) AS INTEGER))\n       || CASE WHEN held_no_amount > 0 THEN ' (' || held_no_amount || ' with no amount yet)' ELSE '' END || '.' END AS finding,\n  CASE WHEN worst_over > 0 THEN worst_site || ' is $' || printf('%,d', CAST(round(worst_over / 100.0) AS INTEGER))\n       || ' over, mostly ' || lower(worst_category) || '.' ELSE 'No site is over budget.' END AS main_reason\nFROM headline_figures h;\n\n-- From the totals the sites wrote to the true cost: what each check was worth.\nCREATE VIEW bridge AS\nWITH f AS (SELECT * FROM file_checks JOIN run ON month = report_month),\n     j AS (SELECT * FROM judged  JOIN run ON month = report_month)\nSELECT 1 AS place, 'Adding up the totals the sites wrote' AS step, sum(stated_cents) AS cents FROM f\nUNION ALL SELECT 2, 'Rows missed by a wrong site total', sum(coalesce(gap_cents, 0)) FROM f\nUNION ALL SELECT 3, 'GST taken out', sum(cents - typed_cents) FROM j\nUNION ALL SELECT 4, 'Lines typed in twice', -sum(CASE WHEN status = 'duplicate' THEN cents ELSE 0 END) FROM j\nUNION ALL SELECT 5, 'Rows left out for a person to check', -sum(CASE WHEN status = 'held' THEN coalesce(cents, 0) ELSE 0 END) FROM j\nUNION ALL SELECT 6, 'Cost in the report', sum(CASE WHEN status = 'included' THEN cents ELSE 0 END) FROM j;\n"
 }
];
