-- Step 2b: load the CSV files. Run from the project root folder.
\copy raw.customers FROM 'data/raw/olist_customers_dataset.csv' CSV HEADER ENCODING 'UTF8'
\copy raw.geolocation FROM 'data/raw/olist_geolocation_dataset.csv' CSV HEADER ENCODING 'UTF8'
\copy raw.orders FROM 'data/raw/olist_orders_dataset.csv' CSV HEADER ENCODING 'UTF8'
\copy raw.products FROM 'data/raw/olist_products_dataset.csv' CSV HEADER ENCODING 'UTF8'
\copy raw.sellers FROM 'data/raw/olist_sellers_dataset.csv' CSV HEADER ENCODING 'UTF8'
\copy raw.order_items FROM 'data/raw/olist_order_items_dataset.csv' CSV HEADER ENCODING 'UTF8'
\copy raw.order_payments FROM 'data/raw/olist_order_payments_dataset.csv' CSV HEADER ENCODING 'UTF8'
\copy raw.order_reviews FROM 'data/raw/olist_order_reviews_dataset.csv' CSV HEADER ENCODING 'UTF8'
\copy raw.category_translation FROM 'data/raw/product_category_name_translation.csv' CSV HEADER ENCODING 'UTF8'
ANALYZE;
