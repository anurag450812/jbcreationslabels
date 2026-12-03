// Run: node --test auth-gate.test.js
const test = require("node:test");
const assert = require("node:assert/strict");

let core;
test.before(async () => { core = await import("../netlify/lib/auth-core.mjs"); });

const RFC_SECRET_B32 = "GEZDGNBVGY3TQOJQGEZDGNBVGY3TQOJQ"; // "12345678901234567890"
const COOKIE_SECRET = "x".repeat(48);

function memStore() {
  const m = new Map();
  return {
    m,
    async get(k) { return m.has(k) ? structuredClone(m.get(k)) : null; },
    async setJSON(k, v) { m.set(k, structuredClone(v)); return { modified: true }; },
    async list({ prefix = "" } = {}) { return { blobs: [...m.keys()].filter((k) => k.startsWith(prefix)).map((key) => ({ key, etag: "e" })) }; },
    async delete(k) { m.delete(k); },
  };
}
const ORIGIN = "https://jbcreationslables.netlify.app";
const appNext = async () => new Response("APP", { status: 200, headers: { "content-type": "text/html" } });
function req(path, { method = "GET", cookie, form, origin = ORIGIN, nav = true, accept } = {}) {
  const headers = new Headers({ "user-agent": "Mozilla/5.0 (Windows NT 10.0) Chrome/130.0 Safari/537.36" });
  if (cookie) headers.set("cookie", cookie);
  if (nav) headers.set("sec-fetch-mode", "navigate"); else headers.set("sec-fetch-mode", "no-cors");
  if (accept) headers.set("accept", accept);
  if (method === "POST" && origin) headers.set("origin", origin);
  let body;
  if (form) { body = new URLSearchParams(form).toString(); headers.set("content-type", "application/x-www-form-urlencoded"); }
  return new Request(ORIGIN + path, { method, headers, body });
}
const cookieFrom = (res) => (res.headers.get("set-cookie") || "").split(";")[0];

test("base32 decode", () => {
  assert.equal(new TextDecoder().decode(core.base32Decode(RFC_SECRET_B32)), "12345678901234567890");
  assert.equal(new TextDecoder().decode(core.base32Decode("mzxw6ytb oi======")), "foobar");
  assert.throws(() => core.base32Decode("ABC1"));
});

test("RFC 6238 SHA-1 test vectors (8 digits)", async () => {
  const key = new TextEncoder().encode("12345678901234567890");
  const vectors = [[59, "94287082"], [1111111109, "07081804"], [1111111111, "14050471"], [1234567890, "89005924"], [2000000000, "69279037"], [20000000000, "65353130"]];
  for (const [t, code] of vectors) assert.equal(await core.totp(key, t * 1000, { digits: 8 }), code, `T=${t}`);
});

test("RFC 4226 HOTP vectors (6 digits)", async () => {
  const key = new TextEncoder().encode("12345678901234567890");
  const exp = ["755224", "287082", "359152", "969429", "338314", "254676", "287922", "162583", "399871", "520489"];
  for (let i = 0; i < exp.length; i++) assert.equal(await core.hotp(key, i), exp[i]);
});

test("TOTP verify ±1 step drift, rejects ±2 and malformed", async () => {
  const key = core.base32Decode(RFC_SECRET_B32);
  const now = 1_700_000_000_000;
  const step = core.totpStep(now);
  for (const d of [-1, 0, 1]) assert.equal(await core.verifyTotp(key, await core.hotp(key, step + d), now), step + d);
  for (const d of [-2, 2]) {
    const c = await core.hotp(key, step + d);
    // guard against an (astronomically unlikely) collision with an in-window code
    const inWindow = await Promise.all([-1, 0, 1].map((x) => core.hotp(key, step + x)));
    if (!inWindow.includes(c)) assert.equal(await core.verifyTotp(key, c, now), null);
  }
  assert.equal(await core.verifyTotp(key, "12345", now), null);
  assert.equal(await core.verifyTotp(key, "abcdef", now), null);
});

test("cookie signing, verification and tamper rejection", async () => {
  const id = core.newDeviceId();
  assert.match(id, /^[0-9a-f]{32}$/);
  const v = await core.makeCookieValue(id, COOKIE_SECRET);
  assert.equal(await core.verifyCookieValue(v, COOKIE_SECRET), id);
  assert.equal(await core.verifyCookieValue(v, "y".repeat(48)), null, "wrong secret");
  const other = core.newDeviceId();
  assert.equal(await core.verifyCookieValue(other + v.slice(32), COOKIE_SECRET), null, "swapped id");
  const flipped = v.slice(0, -1) + (v.endsWith("A") ? "B" : "A");
  assert.equal(await core.verifyCookieValue(flipped, COOKIE_SECRET), null, "flipped sig");
  assert.equal(await core.verifyCookieValue("true", COOKIE_SECRET), null);
  const h = core.deviceCookieHeader(v);
  for (const f of ["HttpOnly", "Secure", "SameSite=Lax", "Path=/", "Max-Age=31536000"]) assert.ok(h.includes(f), f);
});

test("revoke logic helpers", () => {
  const recs = [{ id: "a", revoked: false }, { id: "b", revoked: false }, { id: "c", revoked: true, revokedAt: "x" }];
  const out = core.revokeOthers(recs, "a", 0);
  assert.deepEqual(out.map((r) => r.id), ["b"]);
  assert.ok(out[0].revoked && out[0].revokedAt);
  assert.equal(core.isDeviceActive(core.revokeRecord(recs[0], 0)), false);
  assert.equal(core.isDeviceActive(null), false);
});

test("fails closed with 503 when secrets missing", async () => {
  for (const env of [{}, { totpSecret: RFC_SECRET_B32 }, { cookieSecret: COOKIE_SECRET }, { totpSecret: "!!", cookieSecret: COOKIE_SECRET }]) {
    const gate = core.createGate({ store: memStore(), env });
    const res = await gate(req("/"), { next: appNext });
    assert.equal(res.status, 503);
    assert.match(await res.text(), /Setup incomplete/);
  }
});

async function setup() {
  let t = 1_700_000_000_000;
  const store = memStore();
  const gate = core.createGate({ store, env: { totpSecret: RFC_SECRET_B32, cookieSecret: COOKIE_SECRET }, now: () => t });
  const key = core.base32Decode(RFC_SECRET_B32);
  const ctx = { ip: "1.2.3.4", next: appNext };
  async function approve(name) {
    t += 30_000; // new step so replay guard allows it
    const code = await core.hotp(key, core.totpStep(t));
    const res = await gate(req("/_auth/approve", { method: "POST", form: { name, code, next: "/" } }), ctx);
    assert.equal(res.status, 303);
    return cookieFrom(res);
  }
  return { store, gate, key, ctx, approve, advance: (ms) => (t += ms), now: () => t };
}

test("unapproved browsers never get app files", async () => {
  const { gate, ctx } = await setup();
  let r = await gate(req("/"), ctx);
  assert.equal(r.status, 401); assert.match(await r.text(), /Approve this device/);
  r = await gate(req("/script.js", { nav: false }), ctx);
  assert.equal(r.status, 401); assert.equal(await r.text(), "Device not approved");
  r = await gate(req("/", { cookie: "jb_device=deadbeef.forged" }), ctx);
  assert.equal(r.status, 401); assert.match(r.headers.get("set-cookie"), /Max-Age=0/);
  // old client-side flag in a cookie is meaningless
  r = await gate(req("/", { cookie: "jb_device_authorized_v1=true" }), ctx);
  assert.equal(r.status, 401);
});

test("approve flow, cookie re-issue, revoke kicks device out", async () => {
  const { gate, ctx, approve, store } = await setup();
  const c1 = await approve("Office PC");
  let r = await gate(req("/", { cookie: c1 }), ctx);
  assert.equal(r.status, 200); assert.equal(await r.text(), "APP");
  assert.match(r.headers.get("set-cookie"), /Max-Age=31536000/, "navigation re-issues 1-year cookie");
  r = await gate(req("/styles.css", { cookie: c1, nav: false }), ctx);
  assert.equal(r.status, 200);

  const c2 = await approve("Phone");
  r = await gate(req("/_auth/devices", { cookie: c2 }), ctx);
  const page = await r.text();
  assert.equal(r.status, 200); assert.match(page, /Office PC/); assert.match(page, /This device/); assert.match(page, /Log out all other devices/);

  const id1 = c1.split("=")[1].split(".")[0];
  r = await gate(req("/_auth/revoke", { method: "POST", cookie: c2, form: { deviceId: id1 } }), ctx);
  assert.equal(r.status, 303);
  assert.equal((await store.get("devices/" + id1)).revoked, true);
  r = await gate(req("/", { cookie: c1 }), ctx);
  assert.equal(r.status, 401, "revoked device blocked on next navigation");
});

test("revoke-others logs out every device except the current one", async () => {
  const { gate, ctx, approve } = await setup();
  const a = await approve("A"), b = await approve("B"), c = await approve("C");
  const r = await gate(req("/_auth/revoke-others", { method: "POST", cookie: b, form: {} }), ctx);
  assert.equal(r.status, 303);
  assert.equal((await gate(req("/", { cookie: a }), ctx)).status, 401);
  assert.equal((await gate(req("/", { cookie: c }), ctx)).status, 401);
  assert.equal((await gate(req("/", { cookie: b }), ctx)).status, 200);
});

test("rename, logout, CSRF and auth on management endpoints", async () => {
  const { gate, ctx, approve, store } = await setup();
  const a = await approve("Old name");
  const id = a.split("=")[1].split(".")[0];
  let r = await gate(req("/_auth/rename", { method: "POST", cookie: a, form: { deviceId: id, name: "Office PC" } }), ctx);
  assert.equal(r.status, 303); assert.equal((await store.get("devices/" + id)).name, "Office PC");
  r = await gate(req("/_auth/revoke-others", { method: "POST", cookie: a, form: {}, origin: "https://evil.example" }), ctx);
  assert.equal(r.status, 403, "cross-origin POST rejected");
  r = await gate(req("/_auth/revoke", { method: "POST", form: { deviceId: id } }), ctx);
  assert.equal(r.status, 401, "unauthenticated revoke rejected");
  r = await gate(req("/_auth/logout", { method: "POST", cookie: a, form: {} }), ctx);
  assert.equal(r.status, 303);
  assert.equal((await gate(req("/", { cookie: a }), ctx)).status, 401);
});

test("wrong codes are rate limited per IP; codes cannot be replayed", async () => {
  const { gate, ctx, key, now } = await setup();
  for (let i = 0; i < 5; i++) {
    const r = await gate(req("/_auth/approve", { method: "POST", form: { name: "X", code: "000000" } }), ctx);
    assert.ok([401].includes(r.status));
  }
  const good = await core.hotp(key, core.totpStep(now()));
  let r = await gate(req("/_auth/approve", { method: "POST", form: { name: "X", code: good } }), ctx);
  assert.equal(r.status, 429, "locked out even with a correct code");
  // different IP can still approve, but the same code can't be reused
  const ctx2 = { ...ctx, ip: "5.6.7.8" };
  r = await gate(req("/_auth/approve", { method: "POST", form: { name: "Y", code: good } }), ctx2);
  assert.equal(r.status, 303);
  r = await gate(req("/_auth/approve", { method: "POST", form: { name: "Z", code: good } }), { ...ctx, ip: "9.9.9.9" });
  assert.equal(r.status, 401, "replayed code rejected");
});

test("approve rejects cross-origin posts and escapes device names", async () => {
  const { gate, ctx, approve } = await setup();
  let r = await gate(req("/_auth/approve", { method: "POST", form: { name: "X", code: "123456" }, origin: "https://evil.example" }), ctx);
  assert.equal(r.status, 403);
  const c = await approve("<script>alert(1)</script>");
  r = await gate(req("/_auth/devices", { cookie: c }), ctx);
  const t = await r.text();
  assert.ok(!t.includes("<script>alert(1)</script>")); assert.ok(t.includes("&lt;script&gt;"));
});

test("safe redirect target after approval", async () => {
  const { gate, ctx, key, advance, now } = await setup();
  advance(30_000);
  const code = await core.hotp(key, core.totpStep(now()));
  const r = await gate(req("/_auth/approve", { method: "POST", form: { name: "X", code, next: "//evil.example" } }), ctx);
  assert.equal(r.headers.get("location"), "/");
});
