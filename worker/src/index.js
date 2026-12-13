// Drape60 API gateway (Cloudflare Worker).
// Your apps talk to this Worker. It checks who is calling, limits abuse, caches the public catalogue,
// and forwards the request to the Apps Script backend. Later, individual actions can move to Neon here
// without changing the apps, because the request format ({a, d, t, k}) stays the same.

const PUBLIC = new Set(['boot', 'otp', 'verify', 'activity', 'ticket.new', 'tryon.img', 'sparq.cust']);
const MAX_BODY = 15_000_000; // product photos are sent as text, so allow a few MB

const enc = s => new TextEncoder().encode(s);
const b64u = bytes => btoa(String.fromCharCode(...bytes)).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
const unb64u = s => { s = s.replace(/-/g, '+').replace(/_/g, '/'); while (s.length % 4) s += '='; return Uint8Array.from(atob(s), c => c.charCodeAt(0)); };
const safeEq = (a, b) => { if (a.length !== b.length) return false; let r = 0; for (let i = 0; i < a.length; i++) r |= a.charCodeAt(i) ^ b.charCodeAt(i); return r === 0; };

// Same token format as the Apps Script backend: base64url(payload) + "." + base64url(HMAC-SHA256(payload, TOKEN_SECRET))
export async function verifyToken(t, secret) {
  if (typeof t !== 'string') return null; const parts = t.split('.'); if (parts.length !== 2) return null;
  const key = await crypto.subtle.importKey('raw', enc(secret), { name: 'HMAC', hash: 'SHA-256' }, false, ['sign']);
  const sig = b64u(new Uint8Array(await crypto.subtle.sign('HMAC', key, enc(parts[0]))));
  if (!safeEq(sig, parts[1])) return null;
  try { const o = JSON.parse(new TextDecoder().decode(unb64u(parts[0]))); return o.e > Date.now() ? o : null; } catch { return null; }
}

export default {
  async fetch(req, env, ctx) {
    const origin = req.headers.get('Origin') || '';
    const allowed = (env.ALLOWED_ORIGINS || '').split(',').map(s => s.trim()).filter(Boolean);
    const originOk = !origin || allowed.includes(origin);
    const cors = h => {
      if (origin && originOk) { h.set('Access-Control-Allow-Origin', origin); h.set('Vary', 'Origin'); }
      h.set('Access-Control-Allow-Methods', 'POST, OPTIONS'); h.set('Access-Control-Allow-Headers', 'Content-Type'); h.set('Access-Control-Max-Age', '86400');
      h.set('X-Content-Type-Options', 'nosniff'); h.set('Referrer-Policy', 'no-referrer'); return h;
    };
    const json = (o, status = 200, extra = {}) => new Response(JSON.stringify(o), { status, headers: cors(new Headers({ 'Content-Type': 'application/json', 'Cache-Control': 'no-store', ...extra })) });

    if (req.method === 'OPTIONS') return originOk ? new Response(null, { status: 204, headers: cors(new Headers()) }) : new Response(null, { status: 403 });
    if (req.method === 'GET' && new URL(req.url).pathname === '/health') return json({ ok: 1 });
    if (req.method !== 'POST') return json({ err: 'Method not allowed' }, 405);
    if (!originOk) return json({ err: 'Origin not allowed' }, 403);
    if (!env.APPS_SCRIPT_URL) return json({ err: 'Server is not configured' }, 500);

    if (env.RATE_LIMITER) { // optional Workers Rate Limiting binding
      const r = await env.RATE_LIMITER.limit({ key: req.headers.get('CF-Connecting-IP') || 'unknown' });
      if (!r.success) return json({ err: 'Too many requests. Please slow down.' }, 429);
    }
    if ((+req.headers.get('Content-Length') || 0) > MAX_BODY) return json({ err: 'Request too large' }, 413);
    const body = await req.text(); if (body.length > MAX_BODY) return json({ err: 'Request too large' }, 413);
    let msg; try { msg = JSON.parse(body); } catch { return json({ err: 'Bad request' }, 400); }
    const a = String(msg && msg.a || ''); if (!a || a.length > 60) return json({ err: 'Bad request' }, 400);

    if (a === 'sync.export') return json({ err: 'Not allowed' }, 403); // only the GitHub sync job may call this, directly

    if (env.EDGE_AUTH === '1' && env.TOKEN_SECRET && !PUBLIC.has(a) && !a.startsWith('admin.')) {
      if (!(await verifyToken(msg.t, env.TOKEN_SECRET))) return json({ err: 'Please log in again' });
    }

    const ttl = +env.BOOT_CACHE_SECONDS || 0, cacheable = a === 'boot' && !msg.t && ttl > 0;
    const ckey = new Request('https://cache.drape60.internal/boot?' + encodeURIComponent(JSON.stringify(msg.d || {}).slice(0, 300)));
    if (cacheable) {
      const hit = await caches.default.match(ckey);
      if (hit) return new Response(await hit.text(), { headers: cors(new Headers({ 'Content-Type': 'application/json', 'Cache-Control': 'no-store', 'X-Cache': 'HIT' })) });
    }

    let up, text;
    try { up = await fetch(env.APPS_SCRIPT_URL, { method: 'POST', headers: { 'Content-Type': 'text/plain' }, body, redirect: 'follow' }); text = await up.text(); JSON.parse(text); if (!up.ok) throw new Error('bad'); }
    catch { return json({ err: 'Server is busy. Please try again.' }, 502); }

    if (cacheable) ctx.waitUntil(caches.default.put(ckey, new Response(text, { headers: { 'Content-Type': 'application/json', 'Cache-Control': 'public, max-age=' + ttl } })));
    return new Response(text, { headers: cors(new Headers({ 'Content-Type': 'application/json', 'Cache-Control': 'no-store', 'X-Cache': 'MISS' })) });
  },
};
