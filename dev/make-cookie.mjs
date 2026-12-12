// Local testing only: prints a signed session cookie for `wrangler dev`.
// Usage: node dev/make-cookie.mjs <SESSION_SECRET from .dev.vars> <ALLOWED_ACCOUNT>
const enc = new TextEncoder();
const [secret, account] = process.argv.slice(2);
const payload = `${account}|${Date.now() + 86_400_000}`;
const key = await crypto.subtle.importKey("raw", enc.encode(secret), { name: "HMAC", hash: "SHA-256" }, false, ["sign"]);
const sig = await crypto.subtle.sign("HMAC", key, enc.encode(payload));
console.log(Buffer.from(payload).toString("base64url") + "." + Buffer.from(sig).toString("base64url"));
