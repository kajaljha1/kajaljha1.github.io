-- One row for each customer: orders, first and last order, usual gap between orders, net sales after returns.
DROP TABLE IF EXISTS customers;
CREATE TABLE customers AS
WITH order_days AS (SELECT DISTINCT customer, day FROM lines WHERE is_return = 0 AND customer IS NOT NULL),
gaps AS (SELECT customer, julianday(day) - julianday(lag(day) OVER (PARTITION BY customer ORDER BY day)) AS gap FROM order_days),
usual AS (SELECT customer, avg(gap) AS usual_gap FROM gaps GROUP BY customer),
buys AS (SELECT customer, count(DISTINCT invoice) AS orders, min(day) AS first_day, max(day) AS last_day FROM lines WHERE is_return = 0 AND customer IS NOT NULL GROUP BY customer),
net AS (SELECT customer, sum(value) AS net, max(country) AS country FROM lines WHERE customer IS NOT NULL GROUP BY customer)
SELECT b.customer, n.country, b.orders, b.first_day, b.last_day, u.usual_gap, n.net,
       CAST(julianday((SELECT max(day) FROM lines)) - julianday(b.last_day) AS INTEGER) AS days_quiet,
       CASE WHEN julianday((SELECT max(day) FROM lines)) - julianday(b.first_day) <= 60 THEN 'New'
            WHEN b.orders = 1 THEN 'One order'
            WHEN b.orders < 4 THEN 'Occasional'
            WHEN julianday((SELECT max(day) FROM lines)) - julianday(b.last_day) > max(60, 2 * coalesce(u.usual_gap, 0)) THEN 'Slipping away'
            ELSE 'Regular' END AS customer_group
FROM buys b JOIN net n USING (customer) JOIN usual u USING (customer);