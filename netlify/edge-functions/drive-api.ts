// auth-gate (netlify.toml) runs first; this function never streams file bytes.
import { getStore } from "@netlify/blobs";
import type { Config, Context } from "@netlify/edge-functions";
import { createDriveClient, createDriveHandler } from "../lib/drive-core.mjs";
import { readCookie, verifyCookieValue } from "../lib/auth-core.mjs";

try {
  globalThis.addEventListener?.("unhandledrejection", (e: PromiseRejectionEvent) => {
    e.preventDefault();
  });
} catch { /* ignore */ }

let client: ReturnType<typeof createDriveClient> | null = null;
let clientKey = "";

export default async (request: Request, context: Context) => {
  try {
    const sa = Netlify.env.get("GDRIVE_SA_JSON") ?? "";
    const cookieSecret = Netlify.env.get("AUTH_COOKIE_SECRET") ?? "";
    const key = String(sa.length);
    if (!client || clientKey !== key) {
      client = sa ? createDriveClient({ saJsonB64: sa }) : null;
      clientKey = key;
    }
    let store = null;
    try {
      store = getStore({ name: "jb-drive-index", region: "ap-southeast-1" });
    } catch {
      store = null;
    }
    const handler = createDriveHandler({
      client,
      store,
      waitUntil: (p: Promise<unknown>) => context.waitUntil(p),
      verifyDevice: async (req: Request) => !!cookieSecret && !!(await verifyCookieValue(readCookie(req), cookieSecret)),
    });
    return await handler(request);
  } catch (error) {
    return new Response(JSON.stringify({ success: false, message: "Drive fast path error" }), {
      status: 502,
      headers: {
        "content-type": "application/json; charset=utf-8",
        "cache-control": "no-store",
      },
    });
  }
};

export const config: Config = { path: "/api/drive/*" };
