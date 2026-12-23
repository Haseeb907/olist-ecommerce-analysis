-- Headline totals used to check that SQL, Python, Excel and Power BI data agree.
SELECT json_build_object(
  'delivered_orders', count(*), 'revenue', sum(item_revenue), 'freight', sum(freight), 'paid', sum(paid),
  'customers', count(DISTINCT customer_unique_id), 'deliveries_with_date', count(delay_days),
  'late_orders', count(*) FILTER (WHERE delay_days > 0), 'reviews_delivered', count(review_score),
  'bad_reviews_delivered', count(*) FILTER (WHERE review_score <= 2))
FROM analytics.orders WHERE is_delivered;
