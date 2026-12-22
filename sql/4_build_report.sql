-- STEP 4. The figures the report shows, for the month in run(report_month).

CREATE VIEW report_months AS   -- financial year to date
SELECT DISTINCT b.month FROM budget b, run
WHERE b.month <= run.report_month
  AND b.month >= (SELECT CASE WHEN CAST(substr(report_month, 6, 2) AS INTEGER) >= value
                              THEN substr(report_month, 1, 4) ELSE substr(report_month, 1, 4) - 1 END
                         || '-' || printf('%02d', value)
                  FROM run, rules WHERE rule LIKE 'Financial year%');

CREATE TABLE month_costs AS   -- actual against budget, one row per month, site and category
SELECT b.month, b.job, s.site, b.category, b.cents AS budget,
       coalesce((SELECT sum(j.cents) FROM judged j
                 WHERE j.status = 'included' AND j.month = b.month AND j.job = b.job AND j.category = b.category), 0) AS actual
FROM budget b JOIN sites s ON s.job = b.job
WHERE b.month IN (SELECT month FROM report_months);

CREATE VIEW by_site AS
SELECT job, site,
       sum(CASE WHEN month = report_month THEN budget END) AS budget,
       sum(CASE WHEN month = report_month THEN actual END) AS actual,
       sum(CASE WHEN month = report_month THEN actual - budget END) AS over,
       sum(budget) AS budget_ytd, sum(actual) AS actual_ytd, sum(actual - budget) AS over_ytd
FROM month_costs, run GROUP BY job, site;

CREATE VIEW by_site_category AS
SELECT job, site, category, budget, actual, actual - budget AS over
FROM month_costs, run WHERE month = report_month;

CREATE VIEW by_month AS
SELECT month, sum(budget) AS budget, sum(actual) AS actual FROM month_costs GROUP BY month;

CREATE VIEW by_supplier AS
SELECT supplier, count(*) AS lines, sum(cents) AS cents
FROM judged, run WHERE status = 'included' AND month = report_month
GROUP BY supplier ORDER BY cents DESC;

-- What was fixed, counted. scope is 'month' (the report month) or 'all' (every file read).
CREATE VIEW fixes AS
WITH scoped AS (
  SELECT 'all' AS scope, month FROM (SELECT DISTINCT month FROM site_files)
  UNION ALL SELECT 'month', report_month FROM run
)
SELECT scope, 1 AS place, 'Dates typed as text or numbers, turned into real dates' AS fix,
       sum(date IS NOT NULL AND (typeof(date_raw) <> 'text' OR date_raw <> date)) AS n
FROM scoped JOIN judged USING (month) GROUP BY scope
UNION ALL SELECT scope, 2, 'Supplier names spelled another way, matched to one name', sum(supplier_known AND supplier_raw <> supplier)
FROM scoped JOIN judged USING (month) GROUP BY scope
UNION ALL SELECT scope, 3, 'Cost categories typed another way, matched to one list', sum(category IS NOT NULL AND coalesce(category_raw, sheet) <> category)
FROM scoped JOIN judged USING (month) GROUP BY scope
UNION ALL SELECT scope, 4, 'Amounts typed as text, turned into numbers', sum(cents IS NOT NULL AND typeof(amount_raw) = 'text')
FROM scoped JOIN judged USING (month) GROUP BY scope
UNION ALL SELECT scope, 5, 'Amounts with GST in them, GST taken out', sum(cents IS NOT NULL AND has_gst)
FROM scoped JOIN judged USING (month) GROUP BY scope
UNION ALL SELECT scope, 6, 'Lines typed in twice, second copy removed', sum(status = 'duplicate')
FROM scoped JOIN judged USING (month) GROUP BY scope
UNION ALL SELECT scope, 7, 'Total, subtotal, note and repeated heading rows skipped', count(*)
FROM scoped JOIN site_files USING (month) JOIN sheet_rows USING (file) WHERE kind <> 'cost' GROUP BY scope;

CREATE VIEW headline_figures AS
WITH t AS (SELECT sum(budget) AS budget, sum(actual) AS actual, sum(over) AS over,
                  sum(budget_ytd) AS budget_ytd, sum(actual_ytd) AS actual_ytd, sum(over_ytd) AS over_ytd FROM by_site),
worst AS (SELECT site, over, job FROM by_site ORDER BY over DESC LIMIT 1),
why AS (SELECT category, over FROM by_site_category WHERE job = (SELECT job FROM worst) ORDER BY over DESC LIMIT 1),
waiting AS (SELECT count(*) AS held_rows, count(*) - count(cents) AS held_no_amount, coalesce(sum(cents), 0) AS held_cents
            FROM judged, run WHERE month = report_month AND status = 'held')
SELECT report_month, t.*, worst.job AS worst_job, worst.site AS worst_site, worst.over AS worst_over,
       why.category AS worst_category, why.over AS worst_category_over, waiting.*,
       (SELECT count(DISTINCT id) FROM to_check c WHERE c.month = report_month) AS rows_to_check,
       (SELECT count(*) FROM judged j WHERE j.month = report_month) AS rows_read,
       (SELECT count(*) FROM site_files f WHERE f.month = report_month) AS files_read
FROM run, t, worst, why, waiting;

-- The finding in words, written from the figures. Left out rows are always named beside the total.
CREATE VIEW headline AS
SELECT h.*,
  'Cost is $' || printf('%,d', CAST(round(abs(over) / 100.0) AS INTEGER)) || CASE WHEN over > 0 THEN ' over' ELSE ' under' END || ' budget'
  || '.' AS finding,
  CASE WHEN worst_over > 0 THEN worst_site || ' is $' || printf('%,d', CAST(round(worst_over / 100.0) AS INTEGER))
       || ' over, mostly ' || lower(worst_category) || '.' ELSE 'No site is over budget.' END AS main_reason,
  CASE WHEN held_rows = 0 THEN 'No rows are waiting for a person.' ELSE
       held_rows || CASE WHEN held_rows = 1 THEN ' row' ELSE ' rows' END || ' worth $' || printf('%,d', CAST(round(held_cents / 100.0) AS INTEGER))
       || CASE WHEN held_no_amount > 0 THEN ' (' || held_no_amount || ' with no amount yet)' ELSE '' END
       || CASE WHEN held_rows = 1 THEN ' is' ELSE ' are' END || ' not counted until a person checks.' END AS waiting
FROM headline_figures h;

-- From the totals the sites wrote to the true cost: what each check was worth.
CREATE VIEW bridge AS
WITH f AS (SELECT * FROM file_checks JOIN run ON month = report_month),
     j AS (SELECT * FROM judged  JOIN run ON month = report_month)
SELECT 1 AS place, 'Adding up the totals the sites wrote' AS step, sum(stated_cents) AS cents FROM f
UNION ALL SELECT 2, 'Rows missed by a wrong site total', sum(coalesce(gap_cents, 0)) FROM f
UNION ALL SELECT 3, 'GST taken out', sum(cents - typed_cents) FROM j
UNION ALL SELECT 4, 'Lines typed in twice', -sum(CASE WHEN status = 'duplicate' THEN cents ELSE 0 END) FROM j
UNION ALL SELECT 5, 'Rows left out for a person to check', -sum(CASE WHEN status = 'held' THEN coalesce(cents, 0) ELSE 0 END) FROM j
UNION ALL SELECT 6, 'Cost in the report', sum(CASE WHEN status = 'included' THEN cents ELSE 0 END) FROM j;
