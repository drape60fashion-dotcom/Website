import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { PGlite } from '@electric-sql/pglite';
import { applySnapshot, runSync, ts, getCursor } from '../sync.js';

const schema = fs.readFileSync(new URL('../../neon/schema.sql', import.meta.url), 'utf8');
const snap = () => ({
  Stores: [{ id: 's1', name: 'Youvthi', area: 'HSR', lat: '12.91', lng: '77.64', verifyStatus: 'Verified', kyc: { pan: 'ABCDE1234F' }, docLinks: ['x'] }, { id: 's2', name: 'Kisah', area: 'Madhapur' }],
  Products: [{ id: 1, listingId: 'LST-1001', store: 'Youvthi', n: 'White Kurti', c: 'Kurti', sec: 'Women', p: 1499, hidden: false }, { id: 2, listingId: 'LST-1002', store: 'Youvthi', n: 'Jeans', c: 'Jeans', sec: 'Men', p: '₹1,799' }, { id: 3, listingId: 'LST-1003', store: 'Kisah', n: 'Saree', c: 'Saree', p: 2999, hidden: 'true' }],
  Orders: [
    { id: 'D1-1', orderId: 'D1', store: 'Youvthi', pid: 1, name: 'White Kurti', qty: 1, amt: 1499, status: 'done', custId: 'c1', placed: '2026-11-20T10:30', updated: '2026-11-20T11:15', deliveredAt: '2026-11-20T11:15', history: [{ s: 'new', t: '2026-11-20T10:30' }, { s: 'packing', t: '2026-11-20T10:40' }, { s: 'done', t: '2026-11-20T11:15' }], deliveryOtp: '4321' },
    { id: 'D1-2', orderId: 'D1', store: 'Youvthi', pid: 2, name: 'Jeans', qty: 2, amt: 3598, status: 'done', custId: 'c1', placed: '2026-11-20T10:30', history: '[{"s":"new","t":"2026-11-20T10:30"}]' },
    { id: 'D2-1', orderId: 'D2', store: 'Kisah', pid: 3, name: 'Saree', qty: 1, amt: 2999, status: 'new', custId: 'c2', placed: '2026-11-21T09:00' }],
  Customers: [{ id: 'c1', name: 'Priya', email: 'p@x.com', phone: '9876543210', otp: '111111', joined: '2026-10-01T09:00' }],
  Coupons: [{ code: 'DIWALI15', type: 'pct', value: 15, status: 'approved' }],
  Tickets: [{ id: 'T1', type: 'help', status: 'open', custId: 'c1', subject: 'Late', created: '2026-11-21T10:00' }],
  Settings: [{ key: 'banner', value: '{"text":"Hi"}' }, { key: 'radiusKm', value: 6 }],
  Payments: [{ rzpOrder: 'order_X', custId: 'c1', amount: 5097, status: 'paid', orderId: 'D1', created: '2026-11-20T10:29', paidAt: '2026-11-20T10:30', cart: '[]' }],
  Activity: [{ time: '2026-11-20T10:00', who: 'c1', role: 'customer', action: 'login', detail: '', mins: '' }, { time: '2026-11-20T10:01', who: 'c1', role: 'customer', action: 'view', detail: 'pdp', mins: 2 }],
  activityTotal: 2,
});
const fresh = async () => { const db = new PGlite(); await db.exec(schema); return db; };
const count = async (db, t) => Number((await db.query(`select count(*)::int as n from ${t}`)).rows[0].n);

test('schema can be applied twice', async () => { const db = await fresh(); await db.exec(schema); assert.equal(await count(db, 'orders'), 0); });
test('IST sheet times convert to UTC', () => { assert.equal(ts('2026-11-20T10:30'), '2026-11-20T05:00:00.000Z'); assert.equal(ts('bad'), null); assert.equal(ts(''), null); });

test('first sync loads every table and keeps sensitive data out', async () => {
  const db = await fresh(); const s = await applySnapshot(db, snap());
  assert.deepEqual([s.stores, s.products, s.orders, s.customers, s.coupons, s.tickets, s.settings, s.payments, s.activity], [2, 3, 3, 1, 1, 1, 2, 1, 2]);
  const st = (await db.query(`select raw from stores where id='s1'`)).rows[0].raw; assert.ok(!('kyc' in st) && !('docLinks' in st));
  const o = (await db.query(`select raw from orders where id='D1-1'`)).rows[0].raw; assert.ok(!('deliveryOtp' in o));
  const c = (await db.query(`select raw from customers where id='c1'`)).rows[0].raw; assert.ok(!('otp' in c));
  const p = (await db.query(`select price, hidden from products where id='2'`)).rows[0]; assert.equal(Number(p.price), 1799);
  assert.equal((await db.query(`select hidden from products where id='3'`)).rows[0].hidden, true);
  assert.equal((await db.query(`select placed_at from orders where id='D1-1'`)).rows[0].placed_at.toISOString(), '2026-11-20T05:00:00.000Z');
  assert.deepEqual((await db.query(`select value from settings where key='banner'`)).rows[0].value, { text: 'Hi' });
});

test('order history becomes events, and re-running changes nothing', async () => {
  const db = await fresh(); await applySnapshot(db, snap());
  const n1 = await count(db, 'order_events'); assert.equal(n1, 5); // 3 + 1 + 1 (status fallback)
  await applySnapshot(db, snap());
  assert.equal(await count(db, 'order_events'), n1); assert.equal(await count(db, 'orders'), 3); assert.equal(await count(db, 'products'), 3);
  const s2 = snap(); s2.Orders[2].status = 'packing'; s2.Orders[2].history = [{ s: 'new', t: '2026-11-21T09:00' }, { s: 'packing', t: '2026-11-21T09:05' }];
  await applySnapshot(db, s2); assert.equal((await db.query(`select status from orders where id='D2-1'`)).rows[0].status, 'packing');
  assert.equal((await db.query(`select count(*)::int n from order_events where line_id='D2-1'`)).rows[0].n, 2);
});

test('removed products are soft deleted, and an empty export deletes nothing', async () => {
  const db = await fresh(); await applySnapshot(db, snap());
  const s2 = snap(); s2.Products = s2.Products.slice(0, 2); await applySnapshot(db, s2);
  assert.equal((await db.query(`select count(*)::int n from products where deleted_at is not null`)).rows[0].n, 1);
  const s3 = snap(); s3.Products = []; await applySnapshot(db, s3);
  assert.equal((await db.query(`select count(*)::int n from products where deleted_at is not null`)).rows[0].n, 1);
  await applySnapshot(db, snap()); assert.equal((await db.query(`select count(*)::int n from products where deleted_at is not null`)).rows[0].n, 0);
});

test('a failed run leaves no partial data and is logged', async () => {
  const db = await fresh(); const bad = snap(); bad.Orders = [{ id: 'X', qty: 'many', amt: 'free', placed: 'never' }];
  await applySnapshot(db, bad).catch(() => {}); // bad values become nulls, not errors
  const db2 = await fresh();
  await assert.rejects(() => runSync(db2, { url: 'u', key: 'k', fetchSnapshot: async () => { throw new Error('Export refused: Not allowed'); } }), /refused/);
  const r = (await db2.query(`select ok, error from sync_runs`)).rows[0]; assert.equal(r.ok, false); assert.match(r.error, /refused/); assert.equal(await count(db2, 'orders'), 0);
});

test('runSync tracks the activity cursor and logs success', async () => {
  const db = await fresh(); let seen = [];
  const f = async ({ from }) => { seen.push(from); const s = snap(); s.Activity = s.Activity.slice(from); return s; };
  await runSync(db, { url: 'u', key: 'k', fetchSnapshot: f }); assert.equal(await getCursor(db), 2); assert.equal(await count(db, 'activity'), 2);
  await runSync(db, { url: 'u', key: 'k', fetchSnapshot: f }); assert.deepEqual(seen, [0, 2]); assert.equal(await count(db, 'activity'), 2);
  assert.equal((await db.query(`select count(*)::int n from sync_runs where ok`)).rows[0].n, 2);
});

test('reporting views work', async () => {
  const db = await fresh(); await applySnapshot(db, snap());
  const r = (await db.query(`select orders, revenue from v_sales_daily where store_name='Youvthi'`)).rows[0]; assert.equal(Number(r.orders), 1); assert.equal(Number(r.revenue), 5097);
  assert.equal((await db.query(`select count(*)::int n from v_order_funnel`)).rows[0].n, 2);
});
