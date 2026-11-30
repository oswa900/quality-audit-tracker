-- Practice queries for the demo data. They only read data.
-- The cutoff date is 2026-11-30. The main KPIs are in kpis.sql.

-- 1. Pending findings by area and priority.
WITH last_event AS (
    SELECT finding_code, new_status,
           ROW_NUMBER() OVER (PARTITION BY finding_code ORDER BY event_id DESC) AS position
    FROM finding_events
    WHERE event_date <= '2026-11-30'
)
SELECT r.area_name, f.priority, COUNT(*) AS pending
FROM last_event e
JOIN findings f USING (finding_code)
JOIN audits a USING (audit_code)
JOIN areas r USING (area_code)
WHERE e.position = 1 AND e.new_status <> 'Closed'
GROUP BY r.area_name, f.priority
ORDER BY pending DESC, r.area_name, f.priority;

-- 2. On-time rate: correct (all due findings) and misleading (only closed ones).
WITH closures AS (
    SELECT finding_code, event_date AS closed_date
    FROM finding_events
    WHERE new_status = 'Closed' AND event_date <= '2026-11-30'
)
SELECT COUNT(*) AS due_findings,
       COUNT(c.closed_date) AS closed,
       ROUND(100.0 * SUM(c.closed_date IS NOT NULL AND c.closed_date <= f.due_date)
             / NULLIF(COUNT(*), 0), 1) AS correct_pct,
       ROUND(100.0 * SUM(c.closed_date IS NOT NULL AND c.closed_date <= f.due_date)
             / NULLIF(COUNT(c.closed_date), 0), 1) AS misleading_pct
FROM findings f
JOIN audits a USING (audit_code)
LEFT JOIN closures c USING (finding_code)  -- LEFT JOIN keeps the pending findings
WHERE f.due_date < '2026-11-30' AND a.audit_date <= '2026-11-30';

-- 3. Pending findings at the end of each week. The recursive query lists Sundays.
WITH RECURSIVE weeks(week_end) AS (
    SELECT date(MIN(audit_date), 'weekday 0') FROM audits
    UNION ALL
    SELECT date(week_end, '+7 days') FROM weeks
    WHERE date(week_end, '+7 days') <= '2026-11-30'
),
finding_dates AS (
    SELECT f.finding_code, a.audit_date, e.event_date AS closed_date
    FROM findings f
    JOIN audits a USING (audit_code)
    LEFT JOIN finding_events e
        ON e.finding_code = f.finding_code AND e.new_status = 'Closed'
)
SELECT w.week_end, COUNT(d.finding_code) AS pending
FROM weeks w
LEFT JOIN finding_dates d
    ON d.audit_date <= w.week_end
    AND (d.closed_date IS NULL OR d.closed_date > w.week_end)
GROUP BY w.week_end
ORDER BY w.week_end;

-- 4. Planted story: calibration findings in MAQ, before and after October 1.
WITH closures AS (
    SELECT finding_code, event_date AS closed_date
    FROM finding_events
    WHERE new_status = 'Closed' AND event_date <= '2026-11-30'
)
SELECT CASE WHEN a.audit_date < '2026-10-01' THEN 'Before October'
            ELSE 'Since October' END AS period,
       COUNT(*) AS due_findings,
       SUM(c.closed_date IS NOT NULL AND c.closed_date <= f.due_date) AS closed_on_time
FROM findings f
JOIN audits a USING (audit_code)
LEFT JOIN closures c USING (finding_code)
WHERE a.area_code = 'MAQ' AND f.category_code = 'CAL' AND f.due_date < '2026-11-30'
GROUP BY period;

-- 5. Complete history of one finding that was returned at least once.
SELECT finding_code, event_date, new_status, updated_by, comment, evidence_ref
FROM finding_events
WHERE finding_code = (
    SELECT finding_code FROM finding_events
    WHERE new_status = 'Pending Verification'
    GROUP BY finding_code
    HAVING COUNT(*) > 1
    ORDER BY finding_code
    LIMIT 1
)
ORDER BY event_id;

-- 6. Most common problems in the latest import.
SELECT rule_code, severity, COUNT(*) AS issues
FROM import_issues
WHERE import_id = (SELECT MAX(import_id) FROM imports)
GROUP BY rule_code, severity
ORDER BY issues DESC, rule_code;
