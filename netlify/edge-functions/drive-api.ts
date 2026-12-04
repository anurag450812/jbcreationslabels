// The site-wide auth-gate edge function is declared in netlify.toml so it runs
// BEFORE this one; the cookie signature check here is defense in depth.
import type { Config } from "@netlify/edge-functions";
import { createDriveClient, createDriveHandler } from "../lib/drive-core.mjs";
import { readCookie, verifyCookieValue } from "../lib/auth-core.mjs";

type DriveHandler = (request: Request) => Promise<Response>;

let handler: DriveHandler | null = null;
let memoKey = "";

export default async (request: Request) => {
  const sa = Netlify.env.get("GDRIVE_SA_JSON") ?? "";
  const cookieSecret = Netlify.env.get("AUTH_COOKIE_SECRET") ?? "";
  const key = `${sa.length}:${cookieSecret.length}`;
  if (!handler || memoKey !== key) {
    const client = sa ? createDriveClient({ saJsonB64: sa }) : null;
    handler = createDriveHandler({
      client,
      verifyDevice: async (req: Request) => !!cookieSecret && !!(await verifyCookieValue(readCookie(req), cookieSecret)),
    });
    memoKey = key;
  }
  return handler!(request);
};

export const config: Config = { path: "/api/drive/*" };
