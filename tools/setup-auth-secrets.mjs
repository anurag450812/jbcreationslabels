// Run ONCE on Anurag's PC from the linked repo folder:
//   node tools/setup-auth-secrets.mjs
// Generates AUTH_TOTP_SECRET + AUTH_COOKIE_SECRET, stores them in Netlify env
// vars via the Netlify CLI, and writes a QR code PNG to scan with the
// authenticator app. Secrets are never printed to the console.
// Re-running ROTATES both secrets: every device is logged out and the
// authenticator entry must be re-scanned.
import { randomBytes } from "node:crypto";
import { execFileSync } from "node:child_process";
import { existsSync } from "node:fs";
import { tmpdir } from "node:os";
import { dirname, join } from "node:path";

const B32 = "ABCDEFGHIJKLMNOPQRSTUVWXYZ234567";
function base32(buf) {
  let bits = 0, value = 0, out = "";
  for (const b of buf) { value = (value << 8) | b; bits += 8; while (bits >= 5) { out += B32[(value >>> (bits - 5)) & 31]; bits -= 5; } }
  if (bits > 0) out += B32[(value << (5 - bits)) & 31];
  return out;
}
const totp = base32(randomBytes(20));
const cookie = randomBytes(32).toString("base64url");
const SECRETS = [totp, cookie];
const scrub = (s) => SECRETS.reduce((acc, v) => acc.split(v).join("[redacted]"), String(s || ""));

// Call the Netlify CLI through node directly (no shell, so secrets never pass
// through cmd.exe and errors can be scrubbed before printing).
const cliJs = process.env.NETLIFY_CLI_JS ||
  (process.env.APPDATA && join(process.env.APPDATA, "npm", "node_modules", "netlify-cli", "bin", "run.js"));
if (!cliJs || !existsSync(cliJs)) {
  console.error("Netlify CLI not found. Set NETLIFY_CLI_JS to netlify-cli/bin/run.js");
  process.exit(1);
}
function netlify(args) {
  try {
    execFileSync(process.execPath, [cliJs, ...args], { stdio: ["ignore", "pipe", "pipe"] });
    return null;
  } catch (e) {
    return scrub(`${e.stderr || ""}${e.stdout || ""}`).trim().split("\n").slice(-6).join("\n");
  }
}
function setEnv(key, value) {
  // Plain site env var (all contexts/scopes). Stored only on Netlify, never in
  // the repo. (`--secret` prompts interactively on this CLI and silently fails.)
  const err = netlify(["env:set", key, value, "--force"]);
  if (err) { console.error(`✘ Failed to set ${key}:\n${err}`); process.exit(1); }
}
function envKeys() {
  const out = execFileSync(process.execPath, [cliJs, "env:list", "--json", "--context", "production"], { stdio: ["ignore", "pipe", "ignore"] });
  return Object.keys(JSON.parse(String(out)));
}
setEnv("AUTH_TOTP_SECRET", totp);
setEnv("AUTH_COOKIE_SECRET", cookie);
const keys = envKeys();
for (const k of ["AUTH_TOTP_SECRET", "AUTH_COOKIE_SECRET"]) {
  if (!keys.includes(k)) { console.error(`✘ ${k} did not land in Netlify env vars`); process.exit(1); }
  console.log(`✔ ${k} set in Netlify (verified)`);
}

const uri = `otpauth://totp/JB%20Creations:Website?secret=${totp}&issuer=JB%20Creations&algorithm=SHA1&digits=6&period=30`;
const png = join(tmpdir(), "jb-auth-qr.png");
// Run npx through node directly (no shell: the URI contains '&').
const npxCli = join(dirname(process.execPath), "node_modules", "npm", "bin", "npx-cli.js");
try {
  execFileSync(process.execPath, [npxCli, "-y", "qrcode@1", "-o", png, uri], { stdio: ["ignore", "pipe", "pipe"] });
} catch (e) {
  console.error("✘ QR generation failed:", scrub(`${e.stderr || ""}`).trim().split("\n").slice(-4).join("\n"));
  process.exit(1);
}
console.log(`✔ QR code written to ${png}\n  Scan it with Google Authenticator / Authy, then DELETE the file.`);
console.log("Next: trigger a new deploy so the Edge Function picks up the variables.");
