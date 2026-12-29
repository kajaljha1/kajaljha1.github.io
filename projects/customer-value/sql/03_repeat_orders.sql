-- Of the customers who first ordered in a month, how many ordered again in each later month?
DROP TABLE IF EXISTS repeat_orders; DROP TABLE IF EXISTS months;
CREATE TABLE repeat_orders AS
WITH m AS (SELECT DISTINCT customer, substr(day, 1, 7) AS month FROM lines WHERE is_return = 0 AND customer IS NOT NULL),
f AS (SELECT customer, min(month) AS first_month FROM m GROUP BY customer)
SELECT first_month, (substr(month, 1, 4) - substr(first_month, 1, 4)) * 12 + substr(month, 6, 2) - substr(first_month, 6, 2) AS months_later, count(*) AS customers
FROM m JOIN f USING (customer) GROUP BY 1, 2;

CREATE TABLE months AS
SELECT substr(day, 1, 7) AS month, sum(value) AS net, count(DISTINCT CASE WHEN is_return = 0 THEN invoice END) AS orders,
       sum(CASE WHEN customer IS NULL THEN value ELSE 0 END) AS net_unknown
FROM lines GROUP BY 1;