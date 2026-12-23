-- Step 2d: one row per order. Items, payments and reviews are summarised
-- FIRST and joined AFTER, so no amount is ever counted twice.
CREATE VIEW analytics.items_per_order AS
SELECT order_id, count(*) AS items, count(DISTINCT seller_id) AS sellers,
       sum(price) AS item_revenue, sum(freight_value) AS freight
FROM raw.order_items GROUP BY order_id;

CREATE VIEW analytics.payments_per_order AS
SELECT order_id, sum(payment_value) AS paid, max(payment_installments) AS max_installments
FROM raw.order_payments GROUP BY order_id;

-- Some orders have several reviews: keep the latest answer.
CREATE VIEW analytics.review_per_order AS
SELECT DISTINCT ON (order_id) order_id, review_score, review_creation_date
FROM raw.order_reviews
ORDER BY order_id, review_answer_timestamp DESC, review_creation_date DESC, review_id;

CREATE TABLE analytics.orders AS
SELECT o.order_id, c.customer_unique_id, c.customer_state AS state, o.order_status,
       o.order_purchase_timestamp AS purchased_at,
       date_trunc('month', o.order_purchase_timestamp)::date AS order_month,
       o.order_status='delivered' AS is_delivered,
       coalesce(i.items,0) AS items, coalesce(i.sellers,0) AS sellers,
       coalesce(i.item_revenue,0) AS item_revenue, coalesce(i.freight,0) AS freight,
       coalesce(p.paid,0) AS paid,
       r.review_score, r.review_creation_date::date AS review_date,
       o.order_delivered_customer_date::date AS delivered_date,
       o.order_estimated_delivery_date::date AS promised_date,
       o.order_delivered_customer_date::date - o.order_purchase_timestamp::date AS delivery_days,
       -- positive = days late, negative = days early (calendar days)
       CASE WHEN o.order_status='delivered'
            THEN o.order_delivered_customer_date::date - o.order_estimated_delivery_date::date END AS delay_days
FROM raw.orders o
JOIN raw.customers c USING (customer_id)
LEFT JOIN analytics.items_per_order i USING (order_id)
LEFT JOIN analytics.payments_per_order p USING (order_id)
LEFT JOIN analytics.review_per_order r USING (order_id);
ALTER TABLE analytics.orders ADD PRIMARY KEY (order_id);

CREATE VIEW analytics.items AS
SELECT i.order_id, i.order_item_id,
       initcap(replace(coalesce(t.product_category_name_english, p.product_category_name, 'unknown'),'_',' ')) AS category,
       i.price, i.freight_value
FROM raw.order_items i
JOIN raw.products p USING (product_id)
LEFT JOIN raw.category_translation t USING (product_category_name);
ANALYZE analytics.orders;

-- Safety check: stop if the model lost or duplicated any order or amount.
DO $$ BEGIN
  IF (SELECT count(*) FROM analytics.orders) <> (SELECT count(*) FROM raw.orders)
  OR (SELECT sum(item_revenue) FROM analytics.orders) <> (SELECT sum(price) FROM raw.order_items)
  OR (SELECT sum(paid) FROM analytics.orders) <> (SELECT sum(payment_value) FROM raw.order_payments)
  THEN RAISE EXCEPTION 'Order model does not match the raw data'; END IF;
END $$;
