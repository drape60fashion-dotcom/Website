-- Drape60 Neon (Postgres) schema. Safe to run more than once.
-- Each table keeps the important columns plus the full original row in "raw" (jsonb),
-- so new columns added in the apps never break the sync.

create table if not exists stores (
  id text primary key, name text, email text, phone text, status text, verify_status text,
  area text, addr text, lat double precision, lng double precision, radius_km double precision,
  open_time text, close_time text, raw jsonb not null default '{}'::jsonb,
  deleted_at timestamptz, synced_at timestamptz not null default now());
create index if not exists stores_name_idx on stores (name);

create table if not exists products (
  id text primary key, listing_id text, store_name text, name text, section text, category text,
  price numeric(12,2), hidden boolean not null default false, raw jsonb not null default '{}'::jsonb,
  deleted_at timestamptz, synced_at timestamptz not null default now());
create index if not exists products_store_idx on products (store_name);
create index if not exists products_cat_idx on products (category);
create index if not exists products_listing_idx on products (listing_id);

create table if not exists customers (
  id text primary key, email text, phone text, name text, gender text, area text,
  joined_at timestamptz, last_seen_at timestamptz, raw jsonb not null default '{}'::jsonb,
  synced_at timestamptz not null default now());

-- One row per order line (an order with 2 items has 2 rows sharing order_id).
create table if not exists orders (
  id text primary key, order_id text, cust_id text, store_name text, product_id text, product_name text,
  color text, size text, qty integer, amt numeric(12,2), status text, mode text,
  placed_at timestamptz, delivered_at timestamptz, updated_at timestamptz,
  raw jsonb not null default '{}'::jsonb, synced_at timestamptz not null default now());
create index if not exists orders_order_idx on orders (order_id);
create index if not exists orders_store_idx on orders (store_name, placed_at desc);
create index if not exists orders_cust_idx on orders (cust_id);
create index if not exists orders_status_idx on orders (status);

-- Full status history of every order line (append only).
create table if not exists order_events (
  id bigserial primary key, line_id text not null, order_id text, status text not null,
  at_text text not null default '', at timestamptz,
  unique (line_id, status, at_text));
create index if not exists order_events_line_idx on order_events (line_id);

create table if not exists coupons (
  code text primary key, type text, value numeric, status text, raw jsonb not null default '{}'::jsonb,
  deleted_at timestamptz, synced_at timestamptz not null default now());

create table if not exists tickets (
  id text primary key, type text, status text, cust_id text, email text, order_id text, subject text,
  created_at timestamptz, raw jsonb not null default '{}'::jsonb, synced_at timestamptz not null default now());

create table if not exists settings (
  key text primary key, value jsonb, synced_at timestamptz not null default now());

create table if not exists payments (
  rzp_order text primary key, cust_id text, amount numeric(12,2), status text, order_id text,
  created_at timestamptz, paid_at timestamptz, raw jsonb not null default '{}'::jsonb,
  synced_at timestamptz not null default now());

-- Append-only activity log (app opens, logins, security events).
create table if not exists activity (
  id bigserial primary key, at_text text, who text, role text, action text, detail text, mins numeric,
  synced_at timestamptz not null default now());
create index if not exists activity_action_idx on activity (action);

create table if not exists sync_state (key text primary key, value text);
create table if not exists sync_runs (
  id bigserial primary key, started timestamptz not null default now(), finished timestamptz,
  ok boolean, summary jsonb, error text);

-- Handy reports
create or replace view v_sales_daily as
  select date_trunc('day', placed_at) as day, store_name, count(distinct order_id) as orders, sum(amt) as revenue
  from orders where status = 'done' group by 1, 2;
create or replace view v_top_products_30d as
  select store_name, product_name, sum(qty) as units, sum(amt) as revenue
  from orders where status = 'done' and placed_at > now() - interval '30 days' group by 1, 2;
create or replace view v_order_funnel as
  select status, count(*) as lines from orders group by status;
