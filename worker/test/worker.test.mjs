import test from 'node:test';
import assert from 'node:assert/strict';
import crypto from 'node:crypto';
import worker, { verifyToken } from '../src/index.js';

const ORIGIN = 'https://www.drape60fashion.online';
const env = { APPS_SCRIPT_URL: 'https://script.example/exec', ALLOWED_ORIGINS: ORIGIN + ',https://store.drape60fashion.online', BOOT_CACHE_SECONDS: '30', TOKEN_SECRET: 'top-secret-value', EDGE_AUTH: '1' };
let calls = [], reply = { products: [1] }, store = new Map();
globalThis.caches = { default: { async match(r) { const v = store.get(r.url); return v ? new Response(v) : undefined; }, async put(r, res) { store.set(r.url, await res.text()); } } };
globalThis.fetch = async (url, opt) => { calls.push({ url, body: opt.body }); return new Response(typeof reply === 'string' ? reply : JSON.stringify(reply), { status: 200 }); };
const ctx = { waitUntil: p => p };
const post = (msg, h = {}) => new Request('https://api.drape60fashion.online/', { method: 'POST', headers: { Origin: ORIGIN, 'Content-Type': 'text/plain', ...h }, body: typeof msg === 'string' ? msg : JSON.stringify(msg) });
const b64u = b => Buffer.from(b).toString('base64').replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
const mint = (o, secret = env.TOKEN_SECRET) => { const p = b64u(JSON.stringify(o)); return p + '.' + b64u(crypto.createHmac('sha256', secret).update(p).digest()); };
const reset = () => { calls = []; store = new Map(); reply = { ok: 1 }; };

test('preflight is allowed for your sites and refused for others', async () => {
  reset(); let r = await worker.fetch(new Request('https://x/', { method: 'OPTIONS', headers: { Origin: ORIGIN } }), env, ctx);
  assert.equal(r.status, 204); assert.equal(r.headers.get('Access-Control-Allow-Origin'), ORIGIN);
  r = await worker.fetch(new Request('https://x/', { method: 'OPTIONS', headers: { Origin: 'https://evil.com' } }), env, ctx); assert.equal(r.status, 403);
});
test('requests from other websites are refused and never reach the backend', async () => {
  reset(); const r = await worker.fetch(post({ a: 'boot' }, { Origin: 'https://evil.com' }), env, ctx);
  assert.equal(r.status, 403); assert.equal(calls.length, 0);
});
test('public actions are forwarded unchanged', async () => {
  reset(); const body = { a: 'otp', d: { role: 'customer', email: 'a@b.com' } }; const r = await worker.fetch(post(body), env, ctx);
  assert.equal((await r.json()).ok, 1); assert.equal(calls.length, 1); assert.deepEqual(JSON.parse(calls[0].body), body);
});
test('the catalogue is cached for 30 seconds', async () => {
  reset(); reply = { products: [1, 2] };
  const a = await worker.fetch(post({ a: 'boot' }), env, ctx); assert.equal(a.headers.get('X-Cache'), 'MISS');
  const b = await worker.fetch(post({ a: 'boot' }), env, ctx); assert.equal(b.headers.get('X-Cache'), 'HIT'); assert.deepEqual(await b.json(), { products: [1, 2] }); assert.equal(calls.length, 1);
});
test('the sync export can never be reached through the public API', async () => {
  reset(); const r = await worker.fetch(post({ a: 'sync.export', d: { key: 'x' } }), env, ctx); assert.equal(r.status, 403); assert.equal(calls.length, 0);
});
test('edge auth: missing, forged and expired tokens are stopped, real ones pass', async () => {
  reset(); let r = await (await worker.fetch(post({ a: 'order.mine' }), env, ctx)).json(); assert.equal(r.err, 'Please log in again'); assert.equal(calls.length, 0);
  r = await (await worker.fetch(post({ a: 'order.mine', t: mint({ r: 'admin', i: 'x', e: Date.now() + 1e6 }, 'wrong-secret') }), env, ctx)).json(); assert.equal(r.err, 'Please log in again');
  r = await (await worker.fetch(post({ a: 'order.mine', t: mint({ r: 'customer', i: 'c1', e: Date.now() - 1000 }) }), env, ctx)).json(); assert.equal(r.err, 'Please log in again');
  assert.equal(calls.length, 0);
  r = await (await worker.fetch(post({ a: 'order.mine', t: mint({ r: 'customer', i: 'c1', e: Date.now() + 1e6 }) }), env, ctx)).json(); assert.equal(r.ok, 1); assert.equal(calls.length, 1);
});
test('admin login is not blocked by edge auth (the backend decides)', async () => {
  reset(); await worker.fetch(post({ a: 'admin.login', k: 'x' }), env, ctx); assert.equal(calls.length, 1);
});
test('token check matches the Apps Script format', async () => {
  const t = mint({ r: 'store', i: 's1', e: Date.now() + 1e6 }); assert.equal((await verifyToken(t, env.TOKEN_SECRET)).r, 'store'); assert.equal(await verifyToken(t + 'x', env.TOKEN_SECRET), null); assert.equal(await verifyToken('legacytoken', env.TOKEN_SECRET), null);
});
test('bad input and a failing backend give clean errors', async () => {
  reset(); assert.equal((await worker.fetch(post('not json'), env, ctx)).status, 400);
  assert.equal((await worker.fetch(post({ nothing: 1 }), env, ctx)).status, 400);
  reply = '<html>quota exceeded</html>'; const r = await worker.fetch(post({ a: 'otp' }), env, ctx); assert.equal(r.status, 502); assert.match((await r.json()).err, /busy/);
  assert.equal((await worker.fetch(new Request('https://x/', { method: 'GET' }), env, ctx)).status, 405);
  assert.equal((await (await worker.fetch(new Request('https://x/health'), env, ctx)).json()).ok, 1);
});
test('rate limiter binding is honoured', async () => {
  reset(); const r = await worker.fetch(post({ a: 'otp' }), { ...env, RATE_LIMITER: { limit: async () => ({ success: false }) } }, ctx); assert.equal(r.status, 429); assert.equal(calls.length, 0);
});
