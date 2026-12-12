import type { Env } from "./env";
import type { Item } from "./merge";

export interface ItemRow {
	id: string; page_id: string; data_id: string | null; gen_id: string | null; text: string; done: number; heading: string;
	position: number; base_text: string; base_done: number; dirty_text: number; dirty_done: number; pending_create: number;
	conflict_text: string | null; deleted: number; hidden: number; ink_key: string | null; ink_synced: number; updated_at: string;
}

export function rowToItem(r: ItemRow): Item {
	return {
		id: r.id, pageId: r.page_id, dataId: r.data_id, genId: r.gen_id, text: r.text, done: !!r.done, heading: r.heading,
		position: r.position, baseText: r.base_text, baseDone: !!r.base_done, dirtyText: !!r.dirty_text, dirtyDone: !!r.dirty_done,
		pendingCreate: !!r.pending_create, conflictText: r.conflict_text, deleted: !!r.deleted, inkKey: r.ink_key, inkSynced: !!r.ink_synced,
	};
}

export function now() {
	return new Date().toISOString();
}

export async function itemsForPage(env: Env, pageId: string): Promise<Item[]> {
	const { results } = await env.DB.prepare("SELECT * FROM items WHERE page_id = ? AND deleted = 0 ORDER BY position, updated_at").bind(pageId).all<ItemRow>();
	return results.map(rowToItem);
}

/** Insert or update an item. `hidden` is app-only and is never touched here. */
export function upsertItem(env: Env, it: Item): D1PreparedStatement {
	return env.DB.prepare(
		`INSERT INTO items (id, page_id, data_id, gen_id, text, done, heading, position, base_text, base_done, dirty_text, dirty_done,
			pending_create, conflict_text, deleted, ink_key, ink_synced, updated_at)
		 VALUES (?1, ?2, ?3, ?4, ?5, ?6, ?7, ?8, ?9, ?10, ?11, ?12, ?13, ?14, ?15, ?16, ?17, ?18)
		 ON CONFLICT(id) DO UPDATE SET page_id = ?2, data_id = ?3, gen_id = ?4, text = ?5, done = ?6, heading = ?7, position = ?8,
			base_text = ?9, base_done = ?10, dirty_text = ?11, dirty_done = ?12, pending_create = ?13, conflict_text = ?14,
			deleted = ?15, ink_key = ?16, ink_synced = ?17, updated_at = ?18`,
	).bind(
		it.id, it.pageId, it.dataId, it.genId, it.text, it.done ? 1 : 0, it.heading, it.position, it.baseText, it.baseDone ? 1 : 0,
		it.dirtyText ? 1 : 0, it.dirtyDone ? 1 : 0, it.pendingCreate ? 1 : 0, it.conflictText, it.deleted ? 1 : 0, it.inkKey,
		it.inkSynced ? 1 : 0, now(),
	);
}

export async function getSetting(env: Env, key: string): Promise<string | null> {
	const r = await env.DB.prepare("SELECT value FROM settings WHERE key = ?").bind(key).first<{ value: string }>();
	return r?.value ?? null;
}

export async function setSetting(env: Env, key: string, value: string) {
	await env.DB.prepare("INSERT INTO settings (key, value) VALUES (?1, ?2) ON CONFLICT(key) DO UPDATE SET value = ?2").bind(key, value).run();
}

export async function log(env: Env, kind: string, detail: string) {
	await env.DB.batch([
		env.DB.prepare("INSERT INTO sync_log (at, kind, detail) VALUES (?, ?, ?)").bind(now(), kind, detail.slice(0, 1000)),
		env.DB.prepare("DELETE FROM sync_log WHERE id < (SELECT MAX(id) - 200 FROM sync_log)"),
	]);
}
