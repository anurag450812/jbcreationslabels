// JB Creations – server-side device gate (core logic).
// Pure Web APIs only (crypto.subtle, Request, Response, TextEncoder) so the
// same file runs in Netlify Edge (Deno) and in Node's test runner.

export const COOKIE_NAME = "jb_device";
export const COOKIE_MAX_AGE = 31536000; // 1 year, re-issued on use
export const DEVICE_PREFIX = "devices/";
export const RATE_PREFIX = "ratelimit/";
export const TOTP_LAST_STEP_KEY = "totp/last-step";
export const LAST_SEEN_THROTTLE_MS = 24 * 60 * 60 * 1000; // update lastSeen at most daily
export const DEVICE_CACHE_MS = 15 * 1000; // per-isolate cache for asset requests
export const RATE_WINDOW_MS = 5 * 60 * 1000;
export const RATE_MAX_PER_IP = 5;
export const RATE_MAX_GLOBAL = 30;

const enc = new TextEncoder();

// ---------- Base32 (RFC 4648) ----------
const B32 = "ABCDEFGHIJKLMNOPQRSTUVWXYZ234567";
export function base32Decode(input) {
  const clean = String(input || "").toUpperCase().replace(/[\s-]/g, "").replace(/=+$/, "");
  let bits = 0, value = 0;
  const out = [];
  for (const ch of clean) {
    const idx = B32.indexOf(ch);
    if (idx === -1) throw new Error("Invalid base32 character");
    value = (value << 5) | idx;
    bits += 5;
    if (bits >= 8) {
      out.push((value >>> (bits - 8)) & 0xff);
      bits -= 8;
    }
  }
  return new Uint8Array(out);
}

// ---------- helpers ----------
function b64url(bytes) {
  let s = "";
  for (const b of new Uint8Array(bytes)) s += String.fromCharCode(b);
  return btoa(s).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
}
export function timingSafeEqual(a, b) {
  a = String(a); b = String(b);
  let diff = a.length ^ b.length;
  const n = Math.max(a.length, b.length);
  for (let i = 0; i < n; i++) diff |= (a.charCodeAt(i) || 0) ^ (b.charCodeAt(i) || 0);
  return diff === 0;
}
async function hmac(alg, keyBytes, msgBytes) {
  const key = await crypto.subtle.importKey("raw", keyBytes, { name: "HMAC", hash: alg }, false, ["sign"]);
  return new Uint8Array(await crypto.subtle.sign("HMAC", key, msgBytes));
}
export function escapeHtml(s) {
  return String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
}

// ---------- TOTP (RFC 6238 / RFC 4226) ----------
export async function hotp(keyBytes, counter, digits = 6) {
  const msg = new Uint8Array(8);
  let c = BigInt(counter);
  for (let i = 7; i >= 0; i--) { msg[i] = Number(c & 0xffn); c >>= 8n; }
  const h = await hmac("SHA-1", keyBytes, msg);
  const off = h[h.length - 1] & 0x0f;
  const bin = ((h[off] & 0x7f) << 24) | (h[off + 1] << 16) | (h[off + 2] << 8) | h[off + 3];
  return String(bin % 10 ** digits).padStart(digits, "0");
}
export function totpStep(nowMs, period = 30) {
  return Math.floor(nowMs / 1000 / period);
}
export async function totp(keyBytes, nowMs, { digits = 6, period = 30 } = {}) {
  return hotp(keyBytes, totpStep(nowMs, period), digits);
}
/** Returns the matched time-step (number) or null. Window = ±drift steps. */
export async function verifyTotp(keyBytes, code, nowMs, { digits = 6, period = 30, drift = 1 } = {}) {
  const c = String(code || "").replace(/\s/g, "");
  if (!new RegExp(`^\\d{${digits}}$`).test(c)) return null;
  const step = totpStep(nowMs, period);
  let matched = null;
  for (let d = -drift; d <= drift; d++) {
    if (step + d < 0) continue;
    const cand = await hotp(keyBytes, step + d, digits);
    if (timingSafeEqual(cand, c) && matched === null) matched = step + d;
  }
  return matched;
}

// ---------- signed device cookie ----------
export function newDeviceId() {
  const b = new Uint8Array(16);
  crypto.getRandomValues(b);
  return Array.from(b, (x) => x.toString(16).padStart(2, "0")).join("");
}
export async function signDeviceId(deviceId, secret) {
  return b64url(await hmac("SHA-256", enc.encode(secret), enc.encode(`jb_device:v1:${deviceId}`)));
}
export async function makeCookieValue(deviceId, secret) {
  return `${deviceId}.${await signDeviceId(deviceId, secret)}`;
}
/** Returns deviceId if signature is valid, else null. */
export async function verifyCookieValue(value, secret) {
  if (typeof value !== "string") return null;
  const m = /^([0-9a-f]{32})\.([A-Za-z0-9_-]{43})$/.exec(value);
  if (!m) return null;
  const expected = await signDeviceId(m[1], secret);
  return timingSafeEqual(expected, m[2]) ? m[1] : null;
}
export function deviceCookieHeader(value) {
  return `${COOKIE_NAME}=${value}; Max-Age=${COOKIE_MAX_AGE}; Path=/; HttpOnly; Secure; SameSite=Lax`;
}
export function clearCookieHeader() {
  return `${COOKIE_NAME}=; Max-Age=0; Path=/; HttpOnly; Secure; SameSite=Lax`;
}
export function readCookie(request, name = COOKIE_NAME) {
  const raw = request.headers.get("cookie") || "";
  for (const part of raw.split(";")) {
    const i = part.indexOf("=");
    if (i > -1 && part.slice(0, i).trim() === name) return part.slice(i + 1).trim();
  }
  return null;
}

// ---------- device records ----------
export function isDeviceActive(record) {
  return !!record && record.revoked !== true;
}
export function revokeRecord(record, nowMs) {
  return { ...record, revoked: true, revokedAt: new Date(nowMs).toISOString() };
}
/** Returns updated records for every active device except currentId. */
export function revokeOthers(records, currentId, nowMs) {
  return records.filter((r) => r.id !== currentId && isDeviceActive(r)).map((r) => revokeRecord(r, nowMs));
}
export function sanitizeName(name) {
  const n = String(name || "").replace(/[\u0000-\u001f\u007f]/g, "").trim().slice(0, 60);
  return n;
}
export function summarizeUserAgent(ua = "") {
  ua = String(ua);
  let os = "Unknown OS";
  if (/Windows NT/.test(ua)) os = "Windows";
  else if (/Android/.test(ua)) os = "Android";
  else if (/iPhone|iPad|iPod/.test(ua)) os = "iOS";
  else if (/Mac OS X/.test(ua)) os = "macOS";
  else if (/CrOS/.test(ua)) os = "ChromeOS";
  else if (/Linux/.test(ua)) os = "Linux";
  let br = "Browser";
  if (/Edg\//.test(ua)) br = "Edge";
  else if (/OPR\//.test(ua)) br = "Opera";
  else if (/SamsungBrowser/.test(ua)) br = "Samsung Internet";
  else if (/Firefox\//.test(ua)) br = "Firefox";
  else if (/Chrome\//.test(ua)) br = "Chrome";
  else if (/Safari\//.test(ua)) br = "Safari";
  return `${br} on ${os}`;
}

// ---------- rate limiting ----------
export function rateAllowed(entry, nowMs, max) {
  if (!entry || nowMs - entry.windowStart > RATE_WINDOW_MS) return true;
  return entry.count < max;
}
export function rateBump(entry, nowMs) {
  if (!entry || nowMs - entry.windowStart > RATE_WINDOW_MS) return { count: 1, windowStart: nowMs };
  return { count: entry.count + 1, windowStart: entry.windowStart };
}

// ---------- HTML pages ----------
const CSS = `*{box-sizing:border-box}body{margin:0;font-family:system-ui,-apple-system,Segoe UI,Roboto,sans-serif;background:#f3f4f8;color:#1f2330;min-height:100vh;display:flex;align-items:flex-start;justify-content:center;padding:6vh 16px}
.card{background:#fff;border-radius:14px;box-shadow:0 10px 30px rgba(20,25,60,.08);padding:28px;width:100%;max-width:420px}
.wide{max-width:860px}h1{font-size:20px;margin:0 0 6px}p.sub{margin:0 0 20px;color:#626a7f;font-size:14px}
label{display:block;font-size:13px;font-weight:600;margin:14px 0 6px}input{width:100%;padding:11px 12px;border:1px solid #d5d9e4;border-radius:8px;font-size:15px}
input.code{letter-spacing:.4em;font-size:22px;text-align:center;font-variant-numeric:tabular-nums}
button,.btn{display:inline-block;border:0;border-radius:8px;padding:10px 16px;font-size:14px;font-weight:600;cursor:pointer;text-decoration:none;background:#4f46e5;color:#fff}
button.full{width:100%;margin-top:20px;padding:12px}.danger{background:#dc2626}.ghost{background:#eef0f6;color:#1f2330}
.err{background:#fdecec;color:#b42318;padding:10px 12px;border-radius:8px;font-size:14px;margin-bottom:8px}
.ok{background:#e8f7ee;color:#127a3d;padding:10px 12px;border-radius:8px;font-size:14px;margin-bottom:8px}
.top{display:flex;justify-content:space-between;align-items:center;gap:12px;flex-wrap:wrap;margin-bottom:18px}
table{width:100%;border-collapse:collapse;font-size:14px}th,td{text-align:left;padding:10px 8px;border-bottom:1px solid #eceef4;vertical-align:middle}
th{font-size:12px;color:#626a7f;text-transform:uppercase;letter-spacing:.04em}.badge{background:#e0e7ff;color:#3730a3;border-radius:999px;padding:2px 8px;font-size:11px;font-weight:700;margin-left:6px}
.muted{color:#8a90a2}.row-actions{display:flex;gap:6px;flex-wrap:wrap}.row-actions input{width:140px;padding:6px 8px;font-size:13px}.row-actions button{padding:6px 10px;font-size:13px}
@media(max-width:640px){thead{display:none}td{display:block;border:0;padding:4px 0}tr{display:block;border-bottom:1px solid #eceef4;padding:10px 0}}`;

function page(title, body, { wide = false } = {}) {
  return `<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><meta name="robots" content="noindex,nofollow"><title>${escapeHtml(title)}</title><style>${CSS}</style></head><body><main class="card${wide ? " wide" : ""}">${body}</main></body></html>`;
}
export function approvePage({ error = "", next = "/" } = {}) {
  return page("Approve this device", `<h1>🔐 Approve this device</h1><p class="sub">This device isn't approved yet. Enter a name for it and the 6-digit code from your authenticator app.</p>
${error ? `<div class="err">${escapeHtml(error)}</div>` : ""}
<form method="post" action="/_auth/approve" autocomplete="off">
<input type="hidden" name="next" value="${escapeHtml(next)}">
<label for="name">Device name</label><input id="name" name="name" maxlength="60" placeholder="e.g. Office PC" required>
<label for="code">Authenticator code</label><input id="code" class="code" name="code" inputmode="numeric" pattern="[0-9]{6}" maxlength="6" autocomplete="one-time-code" placeholder="000000" required>
<button class="full" type="submit">Approve</button></form>`);
}
export function setupPage() {
  return page("Setup incomplete", `<h1>⚠️ Setup incomplete</h1><p class="sub">Set <b>AUTH_TOTP_SECRET</b> and <b>AUTH_COOKIE_SECRET</b> in Netlify Environment Variables (Functions scope), then redeploy. Access is blocked until then.</p>`);
}
function fmt(iso) {
  if (!iso) return "—";
  try { return new Date(iso).toLocaleString("en-IN", { timeZone: "Asia/Kolkata", dateStyle: "medium", timeStyle: "short" }) + " IST"; } catch { return iso; }
}
export function devicesPage(records, currentId, { notice = "" } = {}) {
  const active = records.filter(isDeviceActive).sort((a, b) => (a.id === currentId ? -1 : b.id === currentId ? 1 : String(b.lastSeenAt).localeCompare(String(a.lastSeenAt))));
  const revoked = records.filter((r) => !isDeviceActive(r)).sort((a, b) => String(b.revokedAt).localeCompare(String(a.revokedAt)));
  const rows = active.map((r) => `<tr><td><b>${escapeHtml(r.name)}</b>${r.id === currentId ? '<span class="badge">This device</span>' : ""}<div class="muted">${escapeHtml(summarizeUserAgent(r.userAgent))}</div></td>
<td>${fmt(r.createdAt)}</td><td>${fmt(r.lastSeenAt)}</td><td><div class="row-actions">
<form method="post" action="/_auth/rename"><input type="hidden" name="deviceId" value="${r.id}"><input name="name" maxlength="60" value="${escapeHtml(r.name)}" aria-label="New name"><button class="ghost" type="submit">Rename</button></form>
${r.id === currentId
  ? `<form method="post" action="/_auth/logout"><button class="ghost" type="submit">Log out</button></form>`
  : `<form method="post" action="/_auth/revoke"><input type="hidden" name="deviceId" value="${r.id}"><button class="danger" type="submit">Revoke</button></form>`}
</div></td></tr>`).join("");
  const others = active.filter((r) => r.id !== currentId).length;
  const revokedHtml = revoked.length ? `<h2 style="font-size:15px;margin:26px 0 8px">Revoked (${revoked.length})</h2><table><tbody>${revoked.map((r) => `<tr><td class="muted">${escapeHtml(r.name)} · ${escapeHtml(summarizeUserAgent(r.userAgent))}</td><td class="muted">Revoked ${fmt(r.revokedAt)}</td></tr>`).join("")}</tbody></table>` : "";
  return page("Approved devices", `<div class="top"><div><h1>Approved devices</h1><p class="sub" style="margin:0">${active.length} active device${active.length === 1 ? "" : "s"}</p></div>
<div class="row-actions"><a class="btn ghost" href="/">← Back to app</a>
<form method="post" action="/_auth/revoke-others"><button class="danger" type="submit" ${others ? "" : "disabled"}>Log out all other devices${others ? ` (${others})` : ""}</button></form></div></div>
${notice ? `<div class="ok">${escapeHtml(notice)}</div>` : ""}
<table><thead><tr><th>Device</th><th>Added</th><th>Last active</th><th>Actions</th></tr></thead><tbody>${rows}</tbody></table>${revokedHtml}`, { wide: true });
}

// ---------- request handler ----------
const SEC_HEADERS = {
  "content-type": "text/html; charset=utf-8",
  "cache-control": "no-store",
  "x-frame-options": "DENY",
  "x-content-type-options": "nosniff",
  "referrer-policy": "same-origin",
  "x-robots-tag": "noindex, nofollow",
  "content-security-policy": "default-src 'none'; style-src 'unsafe-inline'; form-action 'self'; frame-ancestors 'none'; base-uri 'none'",
};
function html(body, status = 200, extra = {}) {
  const h = new Headers(SEC_HEADERS);
  for (const [k, v] of Object.entries(extra)) h.append(k, v);
  return new Response(body, { status, headers: h });
}
function redirect(location, extra = {}) {
  const h = new Headers({ location, "cache-control": "no-store" });
  for (const [k, v] of Object.entries(extra)) h.append(k, v);
  return new Response(null, { status: 303, headers: h });
}
function isNavigation(request) {
  const mode = request.headers.get("sec-fetch-mode");
  if (mode) return mode === "navigate";
  return request.method === "GET" && (request.headers.get("accept") || "").includes("text/html");
}
function sameOrigin(request) {
  const url = new URL(request.url);
  const origin = request.headers.get("origin");
  if (origin) return origin === url.origin;
  return request.headers.get("sec-fetch-site") === "same-origin";
}
function safeNext(n) {
  n = String(n || "/");
  return n.startsWith("/") && !n.startsWith("//") && !n.startsWith("/\\") && !n.startsWith("/_auth/") ? n : "/";
}

/**
 * store: { get(key,{type:'json',consistency}), setJSON(key,val), list({prefix}), delete(key) }
 * env:   { totpSecret, cookieSecret }
 * now:   () => ms
 */
export function createGate({ store, env, now = () => Date.now() }) {
  const cache = new Map();

  async function getDevice(id, strong) {
    const c = cache.get(id);
    if (!strong && c && now() - c.at < DEVICE_CACHE_MS) return c.record;
    const record = await store.get(DEVICE_PREFIX + id, { type: "json", consistency: strong ? "strong" : "eventual" });
    cache.set(id, { record, at: now() });
    return record;
  }
  async function putDevice(record) {
    await store.setJSON(DEVICE_PREFIX + record.id, record);
    cache.set(record.id, { record, at: now() });
  }
  async function listDevices() {
    const { blobs } = await store.list({ prefix: DEVICE_PREFIX });
    const out = await Promise.all(blobs.map((b) => store.get(b.key, { type: "json", consistency: "strong" })));
    return out.filter(Boolean);
  }
  async function authenticate(request, strong) {
    const deviceId = await verifyCookieValue(readCookie(request), env.cookieSecret);
    if (!deviceId) return null;
    const record = await getDevice(deviceId, strong);
    return isDeviceActive(record) ? record : null;
  }

  async function handleApprove(request, ip) {
    if (!sameOrigin(request)) return html(page("Forbidden", "<h1>Forbidden</h1>"), 403);
    const form = await request.formData();
    const next = safeNext(form.get("next"));
    const name = sanitizeName(form.get("name"));
    const code = String(form.get("code") || "");
    const t = now();
    const ipKey = RATE_PREFIX + "ip-" + (ip || "unknown");
    const globalKey = RATE_PREFIX + "global";
    const [ipEntry, globalEntry] = await Promise.all([
      store.get(ipKey, { type: "json", consistency: "strong" }),
      store.get(globalKey, { type: "json", consistency: "strong" }),
    ]);
    if (!rateAllowed(ipEntry, t, RATE_MAX_PER_IP) || !rateAllowed(globalEntry, t, RATE_MAX_GLOBAL)) {
      return html(approvePage({ error: "Too many attempts. Wait 5 minutes and try again.", next }), 429, { "retry-after": "300" });
    }
    if (!name) return html(approvePage({ error: "Enter a device name.", next }), 400);
    const step = await verifyTotp(base32Decode(env.totpSecret), code, t);
    const lastStep = step === null ? null : await store.get(TOTP_LAST_STEP_KEY, { type: "json", consistency: "strong" });
    if (step === null || (typeof lastStep === "number" && step <= lastStep)) {
      await Promise.all([store.setJSON(ipKey, rateBump(ipEntry, t)), store.setJSON(globalKey, rateBump(globalEntry, t))]);
      return html(approvePage({ error: step === null ? "Wrong or expired code. Try again." : "That code was already used. Wait for the next code.", next }), 401);
    }
    await store.setJSON(TOTP_LAST_STEP_KEY, step);
    await store.delete(ipKey);
    const iso = new Date(t).toISOString();
    const record = { id: newDeviceId(), name, userAgent: (request.headers.get("user-agent") || "").slice(0, 300), createdAt: iso, lastSeenAt: iso, revoked: false, revokedAt: null };
    await putDevice(record);
    return redirect(next, { "set-cookie": deviceCookieHeader(await makeCookieValue(record.id, env.cookieSecret)) });
  }

  async function handleAuthRoute(request, path, ip) {
    const method = request.method;
    if (path === "/_auth/approve" && method === "POST") return handleApprove(request, ip);
    const me = await authenticate(request, true);
    if (!me) {
      if (method === "GET") return html(approvePage({ next: "/" }), 401, readCookie(request) ? { "set-cookie": clearCookieHeader() } : {});
      return html(page("Not approved", "<h1>This device is not approved</h1><p class='sub'><a href='/'>Approve it</a></p>"), 401);
    }
    if (path === "/_auth/devices" && method === "GET") {
      const notice = new URL(request.url).searchParams.get("n");
      const msgs = { revoked: "Device revoked.", others: "All other devices were logged out.", renamed: "Device renamed." };
      return html(devicesPage(await listDevices(), me.id, { notice: msgs[notice] || "" }));
    }
    if (method !== "POST") return html(page("Not found", "<h1>Not found</h1>"), 404);
    if (!sameOrigin(request)) return html(page("Forbidden", "<h1>Forbidden</h1>"), 403);
    const form = await request.formData();
    const t = now();
    if (path === "/_auth/revoke") {
      const id = String(form.get("deviceId") || "");
      const rec = /^[0-9a-f]{32}$/.test(id) ? await getDevice(id, true) : null;
      if (rec && isDeviceActive(rec)) await putDevice(revokeRecord(rec, t));
      if (id === me.id) return redirect("/", { "set-cookie": clearCookieHeader() });
      return redirect("/_auth/devices?n=revoked");
    }
    if (path === "/_auth/revoke-others") {
      const updated = revokeOthers(await listDevices(), me.id, t);
      await Promise.all(updated.map(putDevice));
      return redirect("/_auth/devices?n=others");
    }
    if (path === "/_auth/rename") {
      const id = String(form.get("deviceId") || "");
      const name = sanitizeName(form.get("name"));
      const rec = /^[0-9a-f]{32}$/.test(id) ? await getDevice(id, true) : null;
      if (rec && name) await putDevice({ ...rec, name });
      return redirect("/_auth/devices?n=renamed");
    }
    if (path === "/_auth/logout") {
      await putDevice(revokeRecord(me, t));
      return redirect("/", { "set-cookie": clearCookieHeader() });
    }
    return html(page("Not found", "<h1>Not found</h1>"), 404);
  }

  /** ctx: { ip, next: () => Promise<Response>, waitUntil?: (p) => void } */
  return async function handle(request, ctx) {
    if (!env.totpSecret || !env.cookieSecret || env.cookieSecret.length < 32) return html(setupPage(), 503);
    try { if (base32Decode(env.totpSecret).length < 10) return html(setupPage(), 503); } catch { return html(setupPage(), 503); }

    const url = new URL(request.url);
    if (url.pathname === "/_auth" || url.pathname.startsWith("/_auth/")) return handleAuthRoute(request, url.pathname, ctx.ip);

    const nav = isNavigation(request);
    const me = await authenticate(request, nav);
    if (!me) {
      const extra = readCookie(request) ? { "set-cookie": clearCookieHeader() } : {};
      if (nav || request.method === "GET" && (request.headers.get("accept") || "").includes("text/html")) {
        return html(approvePage({ next: safeNext(url.pathname + url.search) }), 401, extra);
      }
      return new Response("Device not approved", { status: 401, headers: { "content-type": "text/plain", "cache-control": "no-store", ...extra } });
    }

    const t = now();
    const stale = !me.lastSeenAt || t - Date.parse(me.lastSeenAt) > LAST_SEEN_THROTTLE_MS;
    if (stale) {
      const updated = { ...me, lastSeenAt: new Date(t).toISOString() };
      const p = putDevice(updated).catch(() => {});
      if (ctx.waitUntil) ctx.waitUntil(p); else await p;
    }
    const res = await ctx.next();
    if (!nav && !stale) return res;
    // Re-issue the 1-year cookie so approved devices never get logged out.
    const out = new Response(res.body, res);
    out.headers.append("set-cookie", deviceCookieHeader(await makeCookieValue(me.id, env.cookieSecret)));
    if (nav) out.headers.set("cache-control", "private, no-cache");
    return out;
  };
}
