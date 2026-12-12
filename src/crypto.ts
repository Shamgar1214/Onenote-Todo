const enc = new TextEncoder();
const dec = new TextDecoder();

function b64url(buf: ArrayBuffer | Uint8Array): string {
	const bytes = buf instanceof Uint8Array ? buf : new Uint8Array(buf);
	let s = "";
	for (const b of bytes) s += String.fromCharCode(b);
	return btoa(s).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
}

function unb64url(s: string): Uint8Array {
	const pad = s.replace(/-/g, "+").replace(/_/g, "/") + "===".slice((s.length + 3) % 4);
	const bin = atob(pad);
	const out = new Uint8Array(bin.length);
	for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
	return out;
}

async function hmacKey(secret: string) {
	return crypto.subtle.importKey("raw", enc.encode(secret), { name: "HMAC", hash: "SHA-256" }, false, ["sign", "verify"]);
}

async function aesKey(secret: string) {
	const raw = await crypto.subtle.digest("SHA-256", enc.encode("onenote-todo/aes/" + secret));
	return crypto.subtle.importKey("raw", raw, "AES-GCM", false, ["encrypt", "decrypt"]);
}

/** A signed value: payload.signature, both base64url. */
export async function sign(secret: string, payload: string): Promise<string> {
	const sig = await crypto.subtle.sign("HMAC", await hmacKey(secret), enc.encode(payload));
	return b64url(enc.encode(payload)) + "." + b64url(sig);
}

export async function verify(secret: string, token: string | undefined): Promise<string | null> {
	if (!token) return null;
	const [p, s] = token.split(".");
	if (!p || !s) return null;
	try {
		const payload = dec.decode(unb64url(p));
		const ok = await crypto.subtle.verify("HMAC", await hmacKey(secret), unb64url(s), enc.encode(payload));
		return ok ? payload : null;
	} catch {
		return null;
	}
}

export async function encrypt(secret: string, plain: string): Promise<string> {
	const iv = crypto.getRandomValues(new Uint8Array(12));
	const ct = await crypto.subtle.encrypt({ name: "AES-GCM", iv }, await aesKey(secret), enc.encode(plain));
	return b64url(iv) + "." + b64url(ct);
}

export async function decrypt(secret: string, box: string): Promise<string> {
	const [iv, ct] = box.split(".");
	const pt = await crypto.subtle.decrypt({ name: "AES-GCM", iv: unb64url(iv) }, await aesKey(secret), unb64url(ct));
	return dec.decode(pt);
}

export function randomToken(bytes = 32): string {
	return b64url(crypto.getRandomValues(new Uint8Array(bytes)));
}

export async function pkceChallenge(verifier: string): Promise<string> {
	return b64url(await crypto.subtle.digest("SHA-256", enc.encode(verifier)));
}
