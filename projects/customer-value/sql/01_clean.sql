-- Keeps product lines with a price, once each. Everything left out is counted in clean_log.
DROP TABLE IF EXISTS lines; DROP TABLE IF EXISTS clean_log;
CREATE TABLE lines AS
SELECT invoice, upper(code) AS code, description, qty, day, price, customer, country, round(qty * price, 4) AS value,
       CASE WHEN qty < 0 THEN 1 ELSE 0 END AS is_return
FROM (SELECT DISTINCT * FROM raw)                      -- the export repeats some lines exactly
WHERE upper(code) GLOB '[0-9][0-9][0-9][0-9][0-9]*'    -- products only: not postage, bank charges or adjustments
  AND price > 0;

CREATE TABLE clean_log AS
WITH once AS (SELECT DISTINCT * FROM raw)
SELECT 1 AS no, 'Lines in the file' AS item, count(*) AS n FROM raw
UNION ALL SELECT 2, 'Exact repeats removed', (SELECT count(*) FROM raw) - (SELECT count(*) FROM once)
UNION ALL SELECT 3, 'Not a product (postage, fees, adjustments)', count(*) FROM once WHERE upper(code) NOT GLOB '[0-9][0-9][0-9][0-9][0-9]*'
UNION ALL SELECT 4, 'Product lines without a price', count(*) FROM once WHERE upper(code) GLOB '[0-9][0-9][0-9][0-9][0-9]*' AND price <= 0
UNION ALL SELECT 5, 'Lines used', count(*) FROM lines
UNION ALL SELECT 6, 'Used lines without a customer number', count(*) FROM lines WHERE customer IS NULL;
CREATE INDEX ix_customer ON lines (customer, day);