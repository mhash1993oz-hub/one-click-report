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
                  sum(budget_ytd) AS budget_ytd, sum(actual_ytd) AS actual_ytd, sum(over_ytd) AS over_ytd,
                  count(*) AS sites, sum(over >= 50) AS sites_over FROM by_site),
worst AS (SELECT site, over, job FROM by_site ORDER BY over DESC LIMIT 1),
why AS (SELECT category, over, (SELECT sum(over) FROM by_site_category WHERE over > 0 AND job = (SELECT job FROM worst)) AS all_overs
        FROM by_site_category WHERE job = (SELECT job FROM worst) ORDER BY over DESC LIMIT 1),
months AS (SELECT month, sum(actual - budget) AS over FROM month_costs WHERE job = (SELECT job FROM worst) GROUP BY month),
streak AS (SELECT count(*) AS n FROM months WHERE month > coalesce((SELECT max(month) FROM months WHERE over < 50), '')),
waiting AS (SELECT count(*) AS held_rows, count(*) - count(cents) AS held_no_amount, coalesce(sum(cents), 0) AS held_cents
            FROM judged, run WHERE month = report_month AND status = 'held')
SELECT report_month, t.*, worst.job AS worst_job, worst.site AS worst_site, worst.over AS worst_over, streak.n AS worst_months,
       why.category AS worst_category, why.over AS worst_category_over, why.all_overs AS worst_all_overs, waiting.*,
       (SELECT count(DISTINCT id) FROM to_check c WHERE c.month = report_month) AS rows_to_check,
       (SELECT count(*) FROM judged j WHERE j.month = report_month) AS rows_read,
       (SELECT count(*) FROM site_files f WHERE f.month = report_month) AS files_read
FROM run, t, worst, why, streak, waiting;

-- The findings in words, written from the figures. Every amount is shown in whole dollars.
CREATE VIEW headline AS
WITH words AS (
  SELECT h.*,
         '$' || printf('%,d', CAST(round(abs(over) / 100.0) AS INTEGER))              AS over_text,
         '$' || printf('%,d', CAST(round(worst_over / 100.0) AS INTEGER))             AS worst_text,
         '$' || printf('%,d', CAST(round(held_cents / 100.0) AS INTEGER))             AS held_text,
         '$' || printf('%,d', CAST(round(abs(over + held_cents) / 100.0) AS INTEGER)) AS with_held_text
  FROM headline_figures h
)
SELECT w.*,
  CASE WHEN abs(over) < 50 THEN 'Cost is right on budget.'
       ELSE 'Cost is ' || over_text || ' ('
            || CASE WHEN abs(over) * 2000 < budget THEN 'less than 0.1' ELSE printf('%.1f', abs(over) * 100.0 / budget) END || '%) '
            || CASE WHEN over > 0 THEN 'over' ELSE 'under' END || ' budget.' END AS finding,
  -- "Mostly" is only used when one category makes up more than half of the overspend.
  CASE WHEN worst_over < 50 THEN 'No site is over budget.'
       ELSE worst_site || ' is ' || worst_text || ' over, '
            || CASE WHEN worst_category_over * 2 > worst_all_overs THEN 'mostly ' ELSE 'led by ' END || lower(worst_category) || '.' END AS main_reason,
  -- Rows left out are always named beside the total, with what they would do to it.
  CASE WHEN held_rows = 0 THEN 'No rows are waiting for a person.'
       ELSE held_rows || CASE WHEN held_rows = 1 THEN ' row' ELSE ' rows' END
            || CASE WHEN held_no_amount = held_rows THEN ' with no amount yet'
                    WHEN held_no_amount > 0 THEN ' worth ' || held_text || ' (' || held_no_amount || ' with no amount yet)'
                    ELSE ' worth ' || held_text END
            || CASE WHEN held_rows = 1 THEN ' is' ELSE ' are' END || ' not counted until a person checks.'
            || CASE WHEN held_no_amount = held_rows THEN ''
                    ELSE CASE WHEN held_rows = 1 THEN ' With it in' ELSE ' With them in' END || ', cost would be ' || with_held_text
                         || CASE WHEN over + held_cents > 0 THEN ' over' ELSE ' under' END || ' budget.' END
  END AS waiting,
  -- Chart titles that say what the chart shows
  CASE sites_over WHEN 0 THEN 'No site is over budget' WHEN 1 THEN '1 of ' || sites || ' sites is over budget'
       ELSE sites_over || ' of ' || sites || ' sites are over budget' END AS sites_title,
  worst_site || CASE worst_months WHEN 0 THEN ': within budget' WHEN 1 THEN ': over budget this month'
                     ELSE ': over ' || worst_months || ' months in a row' END AS trend_title
FROM words w;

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
