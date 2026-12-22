-- STEP 1. Tidy the raw cells and load the settings, the budget and the file list.
--
-- The reader has already put every non empty cell of every workbook into one table:
--   raw_cells(file, sheet, row, col, value)     row and col count from 1
-- and the month being reported into:
--   run(report_month)                           for example 2026-11

-- "key" is the text with capitals, spaces and punctuation taken out, so that
-- "Inv No.", "INV NO" and "inv  no" all become "invno" and can be matched.
CREATE TABLE cells AS
SELECT file, sheet, row, col, value,
       replace(replace(replace(replace(replace(replace(replace(replace(
         lower(CAST(value AS TEXT)),
         char(160), ''), ' ', ''), '.', ''), ',', ''), '''', ''), '-', ''), '/', ''), '&', 'and') AS key
FROM raw_cells
WHERE trim(replace(CAST(value AS TEXT), char(160), ' ')) <> '';

CREATE INDEX cells_place ON cells (file, sheet, row, col);

-- Settings.xlsx: one sheet per list, headings in row 1.
CREATE TABLE sites AS
SELECT max(CASE WHEN col = 1 THEN value END) AS job,
       max(CASE WHEN col = 2 THEN value END) AS site,
       max(CASE WHEN col = 3 THEN key END)   AS file_word
FROM cells WHERE file = 'Settings.xlsx' AND sheet = 'Sites' AND row > 1
GROUP BY row;

CREATE TABLE heading_words AS
SELECT max(CASE WHEN col = 1 THEN key END)   AS key,
       max(CASE WHEN col = 2 THEN value END) AS field
FROM cells WHERE file = 'Settings.xlsx' AND sheet = 'Column headings' AND row > 1
GROUP BY row;

CREATE TABLE category_words AS
SELECT DISTINCT max(CASE WHEN col = 1 THEN key END) AS key,
       max(CASE WHEN col = 2 THEN value END)        AS category
FROM cells WHERE file = 'Settings.xlsx' AND sheet = 'Categories' AND row > 1
GROUP BY row;

CREATE TABLE supplier_words AS
SELECT DISTINCT max(CASE WHEN col = 1 THEN key END) AS key,
       max(CASE WHEN col = 2 THEN value END)        AS supplier
FROM cells WHERE file = 'Settings.xlsx' AND sheet = 'Suppliers' AND row > 1
GROUP BY row;

CREATE TABLE rules AS
SELECT max(CASE WHEN col = 1 THEN value END) AS rule,
       max(CASE WHEN col = 2 THEN value END) AS value
FROM cells WHERE file = 'Settings.xlsx' AND sheet = 'Rules' AND row > 1
GROUP BY row;

-- Budget FY27.xlsx is wide (one column per month). Turn it into one row per site,
-- category and month. The headings are "Jul 26", "Aug 26" and so on.
CREATE TABLE budget AS
WITH months AS (
  SELECT col, '20' || substr(value, 5, 2) || '-' ||
         printf('%02d', (instr('janfebmaraprmayjunjulaugsepoctnovdec', lower(substr(value, 1, 3))) + 2) / 3) AS month
  FROM cells WHERE file LIKE 'Budget%' AND row = 3 AND col > 3
)
SELECT j.value AS job, c.value AS category, m.month, CAST(round(b.value * 100) AS INTEGER) AS cents
FROM cells b
JOIN months m ON m.col = b.col
JOIN cells j  ON j.file = b.file AND j.row = b.row AND j.col = 1
JOIN cells c  ON c.file = b.file AND c.row = b.row AND c.col = 3
WHERE b.file LIKE 'Budget%' AND b.row > 3;

-- Which site and month does each file belong to? The month comes from the folder
-- name, the site from the word in the file name.
CREATE TABLE site_files AS
SELECT f.file, substr(f.file, 1, 7) AS month, s.job, s.site
FROM (SELECT DISTINCT file FROM cells WHERE file GLOB '[0-9][0-9][0-9][0-9]-[0-9][0-9]/*') f
LEFT JOIN sites s ON instr(lower(f.file), s.file_word) > 0;
