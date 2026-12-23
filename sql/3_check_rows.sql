-- STEP 3. Decide what happens to every row, and prove nothing was lost.
-- Only certain fixes are automatic. Anything needing judgement goes to a person.

CREATE TABLE judged AS
WITH reasons AS (
  SELECT c.*,
         CASE
           WHEN cents IS NULL                 THEN 'No amount'
           WHEN date IS NULL                  THEN 'Date cannot be read'
           WHEN substr(date, 1, 7) <> month   THEN 'Date is outside the month'
           WHEN category IS NULL              THEN 'No category'
         END AS problem
  FROM costs c
),
numbered AS (
  -- The same site, supplier, invoice, description and amount is the same line typed twice.
  SELECT r.*, row_number() OVER (
           PARTITION BY job, supplier, invoice_key, lower(description), cents, problem IS NULL
           ORDER BY month, id) AS copy
  FROM reasons r
)
SELECT n.*,
       CASE WHEN problem IS NOT NULL THEN 'held'
            WHEN copy > 1 AND invoice_key IS NOT NULL THEN 'duplicate'
            ELSE 'included' END AS status
FROM numbered n;

CREATE INDEX judged_status ON judged (status, month, job, category);

-- The usual (median, the middle one) size of a cost for each supplier at each site.
CREATE TABLE usual_size AS
WITH ranked AS (
  SELECT job, supplier, cents,
         row_number() OVER (PARTITION BY job, supplier ORDER BY cents) AS place,
         count(*)     OVER (PARTITION BY job, supplier) AS n
  FROM judged WHERE status = 'included' AND cents > 0
)
SELECT job, supplier, avg(cents) AS cents, max(n) AS n
FROM ranked WHERE place IN ((n + 1) / 2, (n + 2) / 2)
GROUP BY job, supplier;

-- The category each supplier is normally filed under, offered as a suggestion.
CREATE TABLE usual_category AS
SELECT supplier, category FROM (
  SELECT supplier, category, row_number() OVER (PARTITION BY supplier ORDER BY count(*) DESC) AS place
  FROM judged WHERE status = 'included' GROUP BY supplier, category)
WHERE place = 1;

-- The list for a person to look at, each written as the question to answer.
-- "Left out" rows are not in the totals. "Counted" rows are.
CREATE TABLE to_check AS
SELECT j.id, j.month, j.job, j.site, 'Left out' AS in_total,
       CASE j.problem
         WHEN 'No category'         THEN 'Which category is it?'
         WHEN 'No amount'           THEN 'What is the amount?'
         WHEN 'Date cannot be read' THEN 'What is the date?'
         ELSE 'Does it belong in this month?'
       END AS question,
       CASE j.problem
         WHEN 'No category' THEN 'This supplier is usually ' || u.category
         WHEN 'No amount' THEN coalesce('The file says "' || j.amount_raw || '"', 'The cell is empty')
         WHEN 'Date cannot be read' THEN coalesce('The file says "' || j.date_raw || '"', 'The cell is empty')
         ELSE 'Dated ' || CAST(substr(j.date, 9, 2) AS INTEGER) || '/' || CAST(substr(j.date, 6, 2) AS INTEGER) || '/' || substr(j.date, 1, 4)
       END AS detail,
       j.supplier, j.invoice, j.cents, j.file, j.sheet, j.row
FROM judged j LEFT JOIN usual_category u ON u.supplier = j.supplier
WHERE j.status = 'held'
UNION ALL
SELECT j.id, j.month, j.job, j.site, 'Counted', 'Which site does it belong to?',
       'Same invoice also charged to ' || o.site, j.supplier, j.invoice, j.cents, j.file, j.sheet, j.row
FROM judged j
JOIN judged o ON o.invoice_key = j.invoice_key AND o.supplier = j.supplier AND o.job <> j.job
             AND o.cents = j.cents AND o.status = 'included'
WHERE j.status = 'included'
UNION ALL
SELECT j.id, j.month, j.job, j.site, 'Counted', 'Is the amount right?',
       'About ' || CAST(round(j.cents / u.cents) AS INTEGER) || ' times the usual $' || printf('%,d', CAST(round(u.cents / 100) AS INTEGER)),
       j.supplier, j.invoice, j.cents, j.file, j.sheet, j.row
FROM judged j JOIN usual_size u ON u.job = j.job AND u.supplier = j.supplier
WHERE j.status = 'included' AND u.n >= 5
  AND j.cents > u.cents * (SELECT value FROM rules WHERE rule LIKE 'Flag a cost%')
UNION ALL
SELECT j.id, j.month, j.job, j.site, 'Counted', 'Is this a new supplier?', 'The name is not on the supplier list',
       j.supplier, j.invoice, j.cents, j.file, j.sheet, j.row
FROM judged j WHERE j.status = 'included' AND j.supplier_known = 0;

-- One line per expected file: is it there, is every row accounted for, and does our
-- sum of what the site typed match the total the site wrote at the bottom?
CREATE TABLE file_checks AS
WITH months AS (SELECT DISTINCT month FROM site_files),
stated AS (
  SELECT r.file, CAST(round(sum(coalesce(a.amount, g.amount, 0) - coalesce(c.amount, 0)) * 100) AS INTEGER) AS cents
  FROM sheet_rows r
  LEFT JOIN amounts_read a ON a.raw = r.amount_raw
  LEFT JOIN amounts_read g ON g.raw = r.gst_amount_raw
  LEFT JOIN amounts_read c ON c.raw = r.credit_raw
  WHERE r.kind = 'total' GROUP BY r.file
),
counted AS (
  SELECT file, count(*) AS rows_read,
         sum(status = 'included') AS rows_included, sum(status = 'duplicate') AS rows_duplicate, sum(status = 'held') AS rows_held,
         sum(coalesce(typed_cents, 0)) AS typed_cents,
         sum(CASE WHEN status = 'included' THEN cents ELSE 0 END) AS included_cents
  FROM judged GROUP BY file
)
SELECT m.month, s.job, s.site, f.file, c.rows_read, c.rows_included, c.rows_duplicate, c.rows_held,
       t.cents AS stated_cents, c.typed_cents, c.typed_cents - t.cents AS gap_cents, c.included_cents,
       CASE WHEN f.file IS NULL THEN 'File missing'
            WHEN c.file IS NULL THEN 'No cost rows found'
            WHEN t.cents IS NULL THEN 'Site gave no total'
            WHEN c.typed_cents = t.cents THEN 'Agrees'
            ELSE 'Site total is wrong' END AS result
FROM months m CROSS JOIN sites s
LEFT JOIN site_files f ON f.month = m.month AND f.job = s.job
LEFT JOIN counted c ON c.file = f.file
LEFT JOIN stated t ON t.file = f.file;
