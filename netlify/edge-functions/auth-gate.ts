// Netlify Edge Function: server-side device gate for the whole site.
// Every request (HTML, JS, CSS, assets) passes through here first; unapproved
// browsers never receive any app file. Fails closed (503) if secrets are missing.
import type { Config, Context } from "@netlify/edge-functions";
import { getStore } from "@netlify/blobs";
import { createGate } from "../lib/auth-core.mjs";

// Site-wide store, pinned to the Singapore region (closest to India).
// The region must be passed on every getStore call for this store.
const STORE_OPTIONS = { name: "jb-auth-devices", region: "ap-southeast-1" } as const;

let gate: ReturnType<typeof createGate> | null = null;
let gateKey = "";

export default async (request: Request, context: Context) => {
  const totpSecret = Netlify.env.get("AUTH_TOTP_SECRET") ?? "";
  const cookieSecret = Netlify.env.get("AUTH_COOKIE_SECRET") ?? "";
  const key = `${totpSecret.length}:${cookieSecret.length}`;
  try {
    if (!gate || gateKey !== key) {
      gate = createGate({ store: getStore(STORE_OPTIONS), env: { totpSecret, cookieSecret } });
      gateKey = key;
    }
    return await gate(request, {
      ip: context.ip,
      next: () => context.next(),
      waitUntil: (p: Promise<unknown>) => context.waitUntil(p),
    });
  } catch (err) {
    const e = err instanceof Error ? err : new Error(String(err));
    console.error(`auth-gate error: ${e.name}: ${e.message}`);
    return new Response(
      "<!doctype html><html><head><meta charset=\"utf-8\"><title>Temporarily unavailable</title></head><body><h1>Temporarily unavailable</h1><p>The login check is temporarily unavailable. Please reload this page in a few seconds.</p></body></html>",
      {
        status: 503,
        headers: {
          "content-type": "text/html; charset=utf-8",
          "cache-control": "no-store",
          "retry-after": "5",
        },
      },
    );
  }
};

export const config: Config = {
  path: "/*",
  onError: "fail", // fail closed: never serve the app if the gate errors
};
