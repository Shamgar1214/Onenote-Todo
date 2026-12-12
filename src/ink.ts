/**
 * Handwriting: the app sends a PNG of what you wrote. It is kept in D1 (so it can go into OneNote
 * as a picture under the to-do), and, if Azure AI Vision is set up, read into text.
 * Pictures are small (a cropped pen stroke PNG is usually under 100 KB), so D1 holds them fine and the
 * app needs no R2 bucket.
 */
import type { Env } from "./env";

export async function storeInk(env: Env, png: ArrayBuffer): Promise<string> {
	const key = `ink/${crypto.randomUUID()}.png`;
	await env.DB.prepare("INSERT INTO ink(key, png, created) VALUES(?, ?, ?)").bind(key, png, new Date().toISOString()).run();
	return key;
}

export async function loadInk(env: Env, key: string): Promise<ArrayBuffer | null> {
	const row = await env.DB.prepare("SELECT png FROM ink WHERE key = ?").bind(key).first<{ png: ArrayBuffer | number[] }>();
	if (!row?.png) return null;
	return row.png instanceof ArrayBuffer ? row.png : new Uint8Array(row.png).buffer;
}

/** Text guesses for a handwriting picture, best first. Empty when recognition isn't set up or finds nothing. */
export async function recognize(env: Env, png: ArrayBuffer): Promise<{ candidates: string[]; engine: string | null; error?: string }> {
	if (!env.AZURE_VISION_ENDPOINT || !env.AZURE_VISION_KEY) return { candidates: [], engine: null };
	const url = `${env.AZURE_VISION_ENDPOINT.replace(/\/+$/, "")}/computervision/imageanalysis:analyze?api-version=2024-02-01&features=read`;
	const r = await fetch(url, {
		method: "POST",
		headers: { "Ocp-Apim-Subscription-Key": env.AZURE_VISION_KEY, "Content-Type": "application/octet-stream" },
		body: png,
	});
	if (!r.ok) return { candidates: [], engine: "azure", error: `Handwriting reader failed (${r.status})` };
	const j = (await r.json()) as { readResult?: { blocks?: { lines?: { text: string }[] }[] } };
	const lines = (j.readResult?.blocks ?? []).flatMap((b) => b.lines ?? []).map((l) => l.text.trim()).filter(Boolean);
	if (!lines.length) return { candidates: [], engine: "azure" };
	const joined = lines.join(" ");
	const candidates = [joined, ...(lines.length > 1 ? lines : [])];
	return { candidates: [...new Set(candidates)].slice(0, 4), engine: "azure" };
}
