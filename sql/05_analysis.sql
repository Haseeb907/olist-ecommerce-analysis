-- Step 2e: the business questions.
-- Revenue = item price on delivered orders, without freight.
\echo '--- Q1. Headline numbers'
SELECT count(*) AS delivered_orders, sum(item_revenue) AS revenue, sum(freight) AS freight, sum(paid) AS paid,
       round(sum(item_revenue)/count(*),2) AS avg_order_value, count(DISTINCT customer_unique_id) AS customers
FROM analytics.orders WHERE is_delivered;

\echo '--- Q2. Monthly revenue with growth (complete months only)'
WITH m AS (SELECT order_month, count(*) AS orders, sum(item_revenue) AS revenue FROM analytics.orders
           WHERE is_delivered AND order_month BETWEEN '2017-01-01' AND '2018-08-01' GROUP BY 1)
SELECT to_char(order_month,'YYYY-MM') AS month, orders, revenue, round(revenue/orders,2) AS avg_order_value,
       round(100*(revenue/lag(revenue) OVER (ORDER BY order_month)-1),1) AS growth_pct
FROM m ORDER BY 1;

\echo '--- Q3. What drove growth? Jan-Aug 2017 vs Jan-Aug 2018'
SELECT extract(year FROM order_month)::int AS year, count(*) AS orders, sum(item_revenue) AS revenue,
       round(avg(item_revenue),2) AS avg_order_value
FROM analytics.orders
WHERE is_delivered AND extract(year FROM order_month) IN (2017,2018) AND extract(month FROM order_month)<=8
GROUP BY 1 ORDER BY 1;

\echo '--- Q4. Top 10 categories'
SELECT category, count(DISTINCT order_id) AS orders, sum(price) AS revenue,
       round(100*sum(price)/sum(sum(price)) OVER (),1) AS share_pct,
       round(100*sum(sum(price)) OVER (ORDER BY sum(price) DESC)/sum(sum(price)) OVER (),1) AS running_share_pct
FROM analytics.items JOIN analytics.orders USING (order_id)
WHERE is_delivered GROUP BY 1 ORDER BY revenue DESC LIMIT 10;

\echo '--- Q5. Repeat purchases (customer_unique_id)'
WITH c AS (SELECT customer_unique_id, count(*) AS orders, sum(item_revenue) AS revenue
           FROM analytics.orders WHERE is_delivered GROUP BY 1)
SELECT CASE WHEN orders>=3 THEN '3+' ELSE orders::text END AS orders_per_customer, count(*) AS customers,
       round(100.0*count(*)/sum(count(*)) OVER (),2) AS customer_pct, sum(revenue) AS revenue,
       round(100*sum(revenue)/sum(sum(revenue)) OVER (),2) AS revenue_pct
FROM c GROUP BY 1 ORDER BY 1;

\echo '--- Q6. Late deliveries by state'
SELECT state, count(*) AS deliveries, count(*) FILTER (WHERE delay_days>0) AS late,
       round(100.0*count(*) FILTER (WHERE delay_days>0)/count(*),1) AS late_pct,
       round(avg(delivery_days),1) AS avg_delivery_days, round(avg(review_score),2) AS avg_review
FROM analytics.orders WHERE delay_days IS NOT NULL GROUP BY 1 ORDER BY late_pct DESC;

\echo '--- Q7. Review score: late vs on time'
SELECT CASE WHEN delay_days>0 THEN 'Late' ELSE 'On time' END AS delivery, count(review_score) AS reviews,
       round(avg(review_score),2) AS avg_score,
       round(100.0*count(*) FILTER (WHERE review_score<=2)/count(review_score),1) AS bad_review_pct
FROM analytics.orders WHERE delay_days IS NOT NULL GROUP BY 1;
