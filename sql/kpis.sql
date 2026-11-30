-- KPIs on the cutoff date (:as_of). The tests compare this query with pandas.
WITH ranked_events AS (
    SELECT finding_code, event_date, new_status,
           ROW_NUMBER() OVER (PARTITION BY finding_code ORDER BY event_id DESC) AS position,
           LAG(new_status) OVER (PARTITION BY finding_code ORDER BY event_id) AS previous_status
    FROM finding_events
    WHERE event_date <= :as_of
),
current_status AS (  -- the most recent event of each finding
    SELECT finding_code, new_status AS status,
           CASE WHEN new_status = 'Closed' THEN event_date END AS closed_date
    FROM ranked_events
    WHERE position = 1
),
situation AS (
    SELECT a.audit_date, f.due_date, s.closed_date,
           s.status <> 'Closed' AS is_pending,
           f.due_date < :as_of  AS is_due
    FROM findings f
    JOIN audits a USING (audit_code)
    JOIN current_status s USING (finding_code)
    WHERE a.audit_date <= :as_of
)
SELECT COUNT(*) AS total_findings,
       COALESCE(SUM(is_pending), 0) AS pending,
       COALESCE(SUM(NOT is_pending), 0) AS closed,
       COALESCE(SUM(is_pending AND is_due), 0) AS overdue,
       -- NULLIF returns NULL (no data) instead of dividing by zero.
       1.0 * SUM(is_pending AND is_due) / NULLIF(SUM(is_pending), 0) AS overdue_rate,
       COALESCE(SUM(is_due), 0) AS due_findings,
       1.0 * SUM(is_due AND closed_date IS NOT NULL AND closed_date <= due_date)
           / NULLIF(SUM(is_due), 0) AS on_time_rate,
       AVG(julianday(closed_date) - julianday(audit_date)) AS average_days_to_close,
       (SELECT COUNT(DISTINCT finding_code) FROM ranked_events
        WHERE previous_status = 'Pending Verification'
          AND new_status = 'In Progress') AS returned
FROM situation;
