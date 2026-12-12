/**
 * Changing and adding to-dos. Shared by the app's API and the MCP tools.
 * Changes are saved in D1 first and pushed to OneNote in the background; the next sync retries anything unsent.
 */
import { itemsForPage, log, setSetting, upsertItem } from "./db";
import type { Env } from "./env";
import { NotSignedIn, Throttled } from "./graph";
import type { Item } from "./merge";
import { pushPage } from "./sync";

/** A push from an edit failed: the change stays unsent and the next sync retries it. */
export async function pushFailed(env: Env, e: unknown) {
	if (e instanceof Throttled) {
		await setSetting(env, "backoff_until", String(Date.now() + e.retryAfterMs));
		return;
	}
	if (e instanceof NotSignedIn) return;
	await log(env, "error", "Couldn't write to OneNote yet, will retry: " + (e as Error).message.slice(0, 200));
}

export function pushLater(env: Env, ctx: ExecutionContext, pageId: string) {
	ctx.waitUntil(pushPage(env, pageId).catch((e) => pushFailed(env, e)));
}

export interface ItemChange { done?: boolean; text?: string; hidden?: boolean; dismissConflict?: boolean }

/** Tick/untick, new text, hide in the app, or dismiss a conflict note. Null when there's no such item. */
export async function changeItem(env: Env, ctx: ExecutionContext, id: string, body: ItemChange): Promise<Item | null> {
	const row = await env.DB.prepare("SELECT page_id FROM items WHERE id = ? AND deleted = 0").bind(id).first<{ page_id: string }>();
	if (!row) return null;
	const it = (await itemsForPage(env, row.page_id)).find((i) => i.id === id)!;
	if (typeof body.done === "boolean" && body.done !== it.done) {
		it.done = body.done;
		it.dirtyDone = it.done !== it.baseDone;
	}
	if (typeof body.text === "string" && body.text.trim() && body.text.trim() !== it.text) {
		it.text = body.text.trim().slice(0, 2000);
		it.dirtyText = it.text !== it.baseText;
	}
	if (body.dismissConflict) it.conflictText = null;
	const stmts = [upsertItem(env, it)];
	if (typeof body.hidden === "boolean") stmts.push(env.DB.prepare("UPDATE items SET hidden = ? WHERE id = ?").bind(body.hidden ? 1 : 0, it.id));
	await env.DB.batch(stmts);
	pushLater(env, ctx, row.page_id);
	return it;
}

export interface NewItem { id?: string; pageId: string; text: string; heading?: string; inkKey?: string }

/** New to-do. A caller-supplied id makes a retried request harmless (no duplicate). */
export async function addItem(env: Env, ctx: ExecutionContext, b: NewItem): Promise<{ item: Item; duplicate: boolean }> {
	const text = (b.text ?? "").trim().slice(0, 2000);
	if (!b.pageId || !text) throw new Error("pageId and text are needed");
	const id = b.id && /^[0-9a-f-]{36}$/.test(b.id) ? b.id : crypto.randomUUID();
	const exists = await env.DB.prepare("SELECT id FROM items WHERE id = ?").bind(id).first();
	const existing = await itemsForPage(env, b.pageId);
	if (exists) return { item: existing.find((i) => i.id === id)!, duplicate: true };
	const heading = b.heading ?? existing.at(-1)?.heading ?? "";
	const position = Math.max(-1, ...existing.filter((i) => i.heading === heading).map((i) => i.position)) + 0.5;
	const it: Item = {
		id, pageId: b.pageId, dataId: null, genId: null, text, done: false, heading, position, baseText: "", baseDone: false,
		dirtyText: false, dirtyDone: false, pendingCreate: true, conflictText: null, deleted: false,
		inkKey: b.inkKey && b.inkKey.startsWith("ink/") ? b.inkKey : null, inkSynced: false,
	};
	await upsertItem(env, it).run();
	pushLater(env, ctx, b.pageId);
	return { item: it, duplicate: false };
}
