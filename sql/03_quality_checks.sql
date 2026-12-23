-- Step 2c: look for problems BEFORE analysing.
\echo '--- Row counts'
SELECT 'orders' t, count(*) FROM raw.orders UNION ALL
SELECT 'customers', count(*) FROM raw.customers UNION ALL
SELECT 'order_items', count(*) FROM raw.order_items UNION ALL
SELECT 'order_payments', count(*) FROM raw.order_payments UNION ALL
SELECT 'order_reviews', count(*) FROM raw.order_reviews UNION ALL
SELECT 'products', count(*) FROM raw.products UNION ALL
SELECT 'sellers', count(*) FROM raw.sellers UNION ALL
SELECT 'geolocation', count(*) FROM raw.geolocation;

\echo '--- Order status'
SELECT order_status, count(*) FROM raw.orders GROUP BY 1 ORDER BY 2 DESC;

\echo '--- Why we summarise first: orders with more than one row'
SELECT 'items' t, count(*) FROM (SELECT 1 FROM raw.order_items GROUP BY order_id HAVING count(*)>1) x UNION ALL
SELECT 'payments', count(*) FROM (SELECT 1 FROM raw.order_payments GROUP BY order_id HAVING count(*)>1) x UNION ALL
SELECT 'reviews', count(*) FROM (SELECT 1 FROM raw.order_reviews GROUP BY order_id HAVING count(*)>1) x;

\echo '--- What a careless join does to delivered revenue'
SELECT (SELECT sum(price) FROM raw.order_items JOIN raw.orders USING (order_id)
        WHERE order_status='delivered') AS correct_revenue,
       (SELECT sum(i.price) FROM raw.orders o JOIN raw.order_items i USING (order_id)
        LEFT JOIN raw.order_payments p USING (order_id) LEFT JOIN raw.order_reviews r USING (order_id)
        WHERE o.order_status='delivered') AS careless_join_revenue;

\echo '--- Missing values and odd records'
SELECT 'delivered orders without a delivery date' issue, count(*) FROM raw.orders
 WHERE order_status='delivered' AND order_delivered_customer_date IS NULL UNION ALL
SELECT 'orders without items', count(*) FROM raw.orders o WHERE NOT EXISTS (SELECT 1 FROM raw.order_items i WHERE i.order_id=o.order_id) UNION ALL
SELECT 'orders without payment', count(*) FROM raw.orders o WHERE NOT EXISTS (SELECT 1 FROM raw.order_payments p WHERE p.order_id=o.order_id) UNION ALL
SELECT 'orders without review', count(*) FROM raw.orders o WHERE NOT EXISTS (SELECT 1 FROM raw.order_reviews r WHERE r.order_id=o.order_id) UNION ALL
SELECT 'products without category', count(*) FROM raw.products WHERE product_category_name IS NULL UNION ALL
SELECT 'categories without English name', count(DISTINCT product_category_name) FROM raw.products p
 WHERE product_category_name IS NOT NULL AND NOT EXISTS (SELECT 1 FROM raw.category_translation t WHERE t.product_category_name=p.product_category_name) UNION ALL
SELECT 'items with price <= 0', count(*) FROM raw.order_items WHERE price<=0 UNION ALL
SELECT 'delivered before purchase', count(*) FROM raw.orders WHERE order_delivered_customer_date<order_purchase_timestamp;

\echo '--- Orders per month (first and last months are incomplete)'
SELECT to_char(order_purchase_timestamp,'YYYY-MM') m, count(*) FROM raw.orders GROUP BY 1 ORDER BY 1;
