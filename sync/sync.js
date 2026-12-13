// Drape60: one-way sync  Google Sheets (via the Apps Script "sync.export" action)  ->  Neon Postgres.
// Safe to run again and again. Sheets stays the live source for now; Neon becomes the history + reporting copy.
import { fileURLToPath } from 'node:url';

const txt = v => (v === undefined || v === null || v === '' ? null : String(v));
const num = v => { if (v === undefined || v === null || v === '') return null; const n = Number(String(v).replace(/[^\d.\-]/g, '')); return Number.isFinite(n) ? n : null; };
const bool = v => v === true || v === 1 || ['true', '1', 'yes'].includes(String(v).toLowerCase());
export const ts = v => {
  if (!v) return null; let s = String(v).trim();
  if (/^\d{4}-\d\d-\d\dT\d\d:\d\d(:\d\d)?$/.test(s)) s += '+05:30'; // the sheet stores India time without a zone
  const t = Date.parse(s); return Number.isFinite(t) ? new Date(t).toISOString() : null;
};
const strip = (o, re) => Object.fromEntries(Object.entries(o).filter(([k]) => !re.test(k)));
const SENSITIVE = /otp|token|pass|secret|kyc|doclinks/i; // never copy these into Neon

export const TABLES = {
  stores: { sheet: 'Stores', pk: 'id', soft: true,
    cols: ['id', 'name', 'email', 'phone', 'status', 'verify_status', 'area', 'addr', 'lat', 'lng', 'radius_km', 'open_time', 'close_time', 'raw'],
    map: s => ({ id: txt(s.id), name: txt(s.name), email: txt(s.email), phone: txt(s.phone), status: txt(s.status), verify_status: txt(s.verifyStatus), area: txt(s.area), addr: txt(s.addr), lat: num(s.lat), lng: num(s.lng), radius_km: num(s.radiusKm), open_time: txt(s.openTime), close_time: txt(s.closeTime), raw: strip(s, SENSITIVE) }) },
  products: { sheet: 'Products', pk: 'id', soft: true,
    cols: ['id', 'listing_id', 'store_name', 'name', 'section', 'category', 'price', 'hidden', 'raw'],
    map: p => ({ id: txt(p.id), listing_id: txt(p.listingId), store_name: txt(p.store), name: txt(p.n), section: txt(p.sec), category: txt(p.c), price: num(p.p), hidden: bool(p.hidden), raw: strip(p, SENSITIVE) }) },
  customers: { sheet: 'Customers', pk: 'id',
    cols: ['id', 'email', 'phone', 'name', 'gender', 'area', 'joined_at', 'last_seen_at', 'raw'],
    map: c => ({ id: txt(c.id), email: txt(c.email), phone: txt(c.phone), name: txt(c.name), gender: txt(c.gender), area: txt(c.area), joined_at: ts(c.joined), last_seen_at: ts(c.lastSeen), raw: strip(c, SENSITIVE) }) },
  orders: { sheet: 'Orders', pk: 'id',
    cols: ['id', 'order_id', 'cust_id', 'store_name', 'product_id', 'product_name', 'color', 'size', 'qty', 'amt', 'status', 'mode', 'placed_at', 'delivered_at', 'updated_at', 'raw'],
    map: o => ({ id: txt(o.id), order_id: txt(o.orderId), cust_id: txt(o.custId), store_name: txt(o.store), product_id: txt(o.pid), product_name: txt(o.name), color: txt(o.color), size: txt(o.size), qty: num(o.qty), amt: num(o.amt), status: txt(o.status), mode: txt(o.mode), placed_at: ts(o.placed), delivered_at: ts(o.deliveredAt), updated_at: ts(o.updated), raw: strip(o, SENSITIVE) }) },
  coupons: { sheet: 'Coupons', pk: 'code', soft: true,
    cols: ['code', 'type', 'value', 'status', 'raw'],
    map: c => ({ code: txt(c.code), type: txt(c.type), value: num(c.value), status: txt(c.status), raw: strip(c, SENSITIVE) }) },
  tickets: { sheet: 'Tickets', pk: 'id',
    cols: ['id', 'type', 'status', 'cust_id', 'email', 'order_id', 'subject', 'created_at', 'raw'],
    map: t => ({ id: txt(t.id), type: txt(t.type), status: txt(t.status), cust_id: txt(t.custId), email: txt(t.email), order_id: txt(t.orderId), subject: txt(t.subject), created_at: ts(t.created), raw: strip(t, SENSITIVE) }) },
  settings: { sheet: 'Settings', pk: 'key',
    cols: ['key', 'value'],
    map: s => { let v = s.value; if (typeof v === 'string') { try { v = JSON.parse(v); } catch { /* keep as text */ } } return { key: txt(s.key), value: v === undefined ? null : v }; } },
  payments: { sheet: 'Payments', pk: 'rzp_order',
    cols: ['rzp_order', 'cust_id', 'amount', 'status', 'order_id', 'created_at', 'paid_at', 'raw'],
    map: p => ({ rzp_order: txt(p.rzpOrder), cust_id: txt(p.custId), amount: num(p.amount), status: txt(p.status), order_id: txt(p.orderId), created_at: ts(p.created), paid_at: ts(p.paidAt), raw: strip(p, SENSITIVE) }) },
};

async function upsert(db, table, spec, rows) {
  const seen = new Map();
  for (const r of rows) { const m = spec.map(r); if (m[spec.pk]) seen.set(m[spec.pk], m); }
  const list = [...seen.values()]; if (!list.length) return { count: 0, ids: [] };
  const cols = spec.cols, update = cols.filter(c => c !== spec.pk).map(c => `${c}=excluded.${c}`).concat(spec.soft ? ['deleted_at=null'] : [], ['synced_at=now()']).join(', ');
  for (let i = 0; i < list.length; i += 400) {
    const chunk = list.slice(i, i + 400);
    await db.query(`insert into ${table} (${cols.join(',')}) select ${cols.join(',')} from jsonb_populate_recordset(null::${table}, $1::jsonb) on conflict (${spec.pk}) do update set ${update}`, [JSON.stringify(chunk)]);
  }
  return { count: list.length, ids: list.map(x => x[spec.pk]) };
}

async function expandEvents(db, orders) {
  const ev = [];
  for (const o of orders) {
    if (!o.id) continue; let h = o.history; if (typeof h === 'string') { try { h = JSON.parse(h); } catch { h = []; } }
    const list = Array.isArray(h) ? h.slice() : []; if (!list.length && o.status) list.push({ s: o.status, t: o.updated || o.placed || '' });
    for (const x of list) { const st = txt(x && (x.s || x.status)); if (st) ev.push({ line_id: String(o.id), order_id: txt(o.orderId), status: st, at_text: String(x.t || x.at || ''), at: ts(x.t || x.at) }); }
  }
  for (let i = 0; i < ev.length; i += 500)
    await db.query(`insert into order_events (line_id,order_id,status,at_text,at) select line_id,order_id,status,at_text,at from jsonb_populate_recordset(null::order_events,$1::jsonb) on conflict (line_id,status,at_text) do nothing`, [JSON.stringify(ev.slice(i, i + 500))]);
  return ev.length;
}

export async function getCursor(db) { const r = await db.query(`select value from sync_state where key='activity_cursor'`); return r.rows[0] ? Number(r.rows[0].value) || 0 : 0; }

export async function applySnapshot(db, snap) {
  const summary = {}; await db.query('begin');
  try {
    for (const [table, spec] of Object.entries(TABLES)) {
      const rows = Array.isArray(snap[spec.sheet]) ? snap[spec.sheet] : [];
      const { count, ids } = await upsert(db, table, spec, rows); summary[table] = count;
      // rows that vanished from the sheet are marked deleted (never hard-deleted). Skip when the export came back empty, to be safe.
      if (spec.soft && ids.length) await db.query(`update ${table} set deleted_at=now() where deleted_at is null and ${spec.pk} <> all($1::text[])`, [ids]);
    }
    summary.order_events = await expandEvents(db, Array.isArray(snap.Orders) ? snap.Orders : []);
    const act = Array.isArray(snap.Activity) ? snap.Activity : [];
    if (act.length) await db.query(`insert into activity (at_text,who,role,action,detail,mins) select "time",who,role,action,detail,nullif(mins::text,'')::numeric from jsonb_to_recordset($1::jsonb) as x("time" text, who text, role text, action text, detail text, mins text)`, [JSON.stringify(act.map(a => ({ time: String(a.time || ''), who: String(a.who || ''), role: String(a.role || ''), action: String(a.action || ''), detail: String(a.detail || '').slice(0, 300), mins: a.mins === '' || a.mins == null ? '' : String(num(a.mins) ?? '') })))]);
    summary.activity = act.length;
    if (Number.isFinite(snap.activityTotal)) await db.query(`insert into sync_state(key,value) values('activity_cursor',$1) on conflict (key) do update set value=excluded.value`, [String(snap.activityTotal)]);
    await db.query('commit');
  } catch (e) { await db.query('rollback'); throw e; }
  return summary;
}

export async function fetchSnapshot({ url, key, from }) {
  const res = await fetch(url, { method: 'POST', headers: { 'content-type': 'text/plain' }, body: JSON.stringify({ a: 'sync.export', d: { key, activityFrom: from } }), redirect: 'follow' });
  const text = await res.text(); let j; try { j = JSON.parse(text); } catch { throw new Error(`Export did not return JSON (HTTP ${res.status})`); }
  if (j.err) throw new Error('Export refused: ' + j.err); return j;
}

export async function runSync(db, opts) {
  const run = await db.query(`insert into sync_runs default values returning id`); const id = run.rows[0].id;
  try {
    const from = await getCursor(db); let snap = await (opts.fetchSnapshot || fetchSnapshot)({ url: opts.url, key: opts.key, from });
    if (Number.isFinite(snap.activityTotal) && snap.activityTotal < from) snap = await (opts.fetchSnapshot || fetchSnapshot)({ url: opts.url, key: opts.key, from: 0 }); // sheet was trimmed
    const summary = await applySnapshot(db, snap);
    await db.query(`update sync_runs set finished=now(), ok=true, summary=$2::jsonb where id=$1`, [id, JSON.stringify(summary)]); return summary;
  } catch (e) { await db.query(`update sync_runs set finished=now(), ok=false, error=$2 where id=$1`, [id, String(e.message).slice(0, 500)]); throw e; }
}

if (process.argv[1] === fileURLToPath(import.meta.url)) {
  const { DATABASE_URL, APPS_SCRIPT_URL, SYNC_KEY } = process.env;
  if (!DATABASE_URL || !APPS_SCRIPT_URL || !SYNC_KEY) { console.error('Set DATABASE_URL, APPS_SCRIPT_URL and SYNC_KEY'); process.exit(1); }
  const pg = (await import('pg')).default; const pool = new pg.Pool({ connectionString: DATABASE_URL, max: 1 }); const client = await pool.connect();
  try { const s = await runSync(client, { url: APPS_SCRIPT_URL, key: SYNC_KEY }); console.log('Sync ok', JSON.stringify(s)); }
  catch (e) { console.error('Sync failed:', e.message); process.exitCode = 1; }
  finally { client.release(); await pool.end(); }
}
