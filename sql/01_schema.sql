-- Step 2a: create raw tables that mirror the nine CSV files.
DROP SCHEMA IF EXISTS analytics CASCADE;
DROP SCHEMA IF EXISTS raw CASCADE;
CREATE SCHEMA raw;
CREATE SCHEMA analytics;

CREATE TABLE raw.customers (
    customer_id text PRIMARY KEY,          -- a NEW id for every order
    customer_unique_id text NOT NULL,      -- the real person
    customer_zip_code_prefix text, customer_city text, customer_state char(2));
CREATE TABLE raw.geolocation (
    geolocation_zip_code_prefix text, geolocation_lat double precision,
    geolocation_lng double precision, geolocation_city text, geolocation_state char(2));
CREATE TABLE raw.orders (
    order_id text PRIMARY KEY, customer_id text NOT NULL REFERENCES raw.customers,
    order_status text NOT NULL, order_purchase_timestamp timestamp NOT NULL,
    order_approved_at timestamp, order_delivered_carrier_date timestamp,
    order_delivered_customer_date timestamp, order_estimated_delivery_date timestamp);
CREATE TABLE raw.products (
    product_id text PRIMARY KEY, product_category_name text,
    product_name_lenght int, product_description_lenght int, product_photos_qty int,
    product_weight_g int, product_length_cm int, product_height_cm int, product_width_cm int);
CREATE TABLE raw.sellers (
    seller_id text PRIMARY KEY, seller_zip_code_prefix text, seller_city text, seller_state char(2));
CREATE TABLE raw.order_items (
    order_id text REFERENCES raw.orders, order_item_id int,
    product_id text REFERENCES raw.products, seller_id text REFERENCES raw.sellers,
    shipping_limit_date timestamp, price numeric(12,2), freight_value numeric(12,2),
    PRIMARY KEY (order_id, order_item_id));
CREATE TABLE raw.order_payments (
    order_id text REFERENCES raw.orders, payment_sequential int, payment_type text,
    payment_installments int, payment_value numeric(12,2),
    PRIMARY KEY (order_id, payment_sequential));
CREATE TABLE raw.order_reviews (            -- review_id is NOT unique in the source
    review_id text, order_id text REFERENCES raw.orders, review_score int,
    review_comment_title text, review_comment_message text,
    review_creation_date timestamp, review_answer_timestamp timestamp);
CREATE TABLE raw.category_translation (
    product_category_name text PRIMARY KEY, product_category_name_english text);
