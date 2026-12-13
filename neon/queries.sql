-- Useful queries (run in the Neon SQL editor)
-- Sales per day, last 14 days
select day::date, sum(revenue) as revenue, sum(orders) as orders from v_sales_daily
where day > now() - interval '14 days' group by 1 order by 1 desc;
-- Best selling products this month
select * from v_top_products_30d order by units desc limit 20;
-- How long each order took from placed to delivered (minutes)
select order_id, round(extract(epoch from (max(delivered_at) - min(placed_at))) / 60) as minutes
from orders where status = 'done' and delivered_at is not null group by order_id order by minutes desc limit 20;
-- Full history of one order
select e.at, e.status from order_events e where e.order_id = 'REPLACE-ORDER-ID' order by e.at nulls last, e.id;
-- Stores with products but no GPS location
select s.name from stores s where s.deleted_at is null and (s.lat is null or s.lng is null);
-- Slow sellers: listed products with no sale in 30 days
select p.store_name, p.name from products p where p.deleted_at is null
and not exists (select 1 from orders o where o.product_id = p.raw->>'id' and o.status = 'done' and o.placed_at > now() - interval '30 days');
