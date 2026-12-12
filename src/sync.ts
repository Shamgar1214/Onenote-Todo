/**
 * The sync loop.
 *
 * OneNote has no change notifications in Microsoft Graph, so this polls:
 * - every cron run (and when the app asks), list the pages of each tracked section,
 * - re-read a page when its lastModifiedDateTime moved, when it was never read, or when it's "hot"
 *   (viewed in the app in the last 30 minutes, or has unsent changes), because that timestamp can lag,
 * - push the app's pending changes per page: fresh read with ids, merge, one PATCH, read back.
 */
import type { Env } from "./env";
import { listPages, pageContent, PageGone, patchPage, Throttled } from "./graph";
import { mergePage, planPush, type Item } from "./merge";
import { hashTodos, parsePage, type ParsedPage } from "./parse";
import { loadInk } from "./ink";
import { getSetting, itemsForPage, log, now, setSetting, upsertItem } from "./db";

const MAX_READS_PER_RUN = 15;
const HOT_MS = 30 * 60_000;
const MIN_REREAD_MS = 2 * 60_000;

export interface SyncResult { read: number; pushed: number; skipped?: string; error?: string }

export async function backoffUntil(env: Env): Promise<number> {
	return Number((await getSetting(env, "backoff_until")) ?? 0);
}

export async function runSync(env: Env, opts: { pageIds?: string[] } = {}): Promise<SyncResult> {
	const until = await backoffUntil(env);
	if (until > Date.now()) return { read: 0, pushed: 0, skipped: `OneNote asked us to slow down until ${new Date(until).toISOString()}` };
	const res: SyncResult = { read: 0, pushed: 0 };
	try {
		const toRead = await pagesToRead(env, opts.pageIds ?? []);
		for (const id of toRead.slice(0, MAX_READS_PER_RUN)) {
			await pullPage(env, id);
			res.read++;
		}
		const { results } = await env.DB.prepare(
			"SELECT DISTINCT page_id FROM items WHERE deleted = 0 AND (dirty_text = 1 OR dirty_done = 1 OR pending_create = 1)",
		).all<{ page_id: string }>();
		for (const r of results) {
			await pushPage(env, r.page_id);
			res.pushed++;
		}
		await setSetting(env, "last_sync", now());
	} catch (e) {
		if (e instanceof Throttled) {
			await setSetting(env, "backoff_until", String(Date.now() + e.retryAfterMs));
			res.skipped = e.message;
		} else {
			res.error = (e as Error).message;
		}
		await log(env, "sync-error", (e as Error).message);
	}
	return res;
}

/** List tracked sections' pages and decide which to read. */
async function pagesToRead(env: Env, forced: string[]): Promise<string[]> {
	const { results: sections } = await env.DB.prepare("SELECT id FROM sections WHERE tracked = 1").all<{ id: string }>();
	const want = new Set<string>(forced);
	const t = Date.now();
	for (const s of sections) {
		const pages = await listPages(env, s.id);
		const known = new Map(
			(await env.DB.prepare("SELECT page_id, modified, last_pulled, last_viewed FROM pages WHERE section_id = ?").bind(s.id).all<{
				page_id: string; modified: string | null; last_pulled: string | null; last_viewed: string | null;
			}>()).results.map((r) => [r.page_id, r]),
		);
		const stmts: D1PreparedStatement[] = [];
		for (const p of pages) {
			const k = known.get(p.id);
			stmts.push(env.DB.prepare(
				`INSERT INTO pages (page_id, section_id, title, web_url, modified, gone) VALUES (?1, ?2, ?3, ?4, ?5, 0)
				 ON CONFLICT(page_id) DO UPDATE SET section_id = ?2, title = ?3, web_url = ?4, gone = 0`,
			).bind(p.id, s.id, p.title || "Untitled page", p.links?.oneNoteWebUrl?.href ?? null, k?.modified ?? null));
			const hot = k?.last_viewed && t - Date.parse(k.last_viewed) < HOT_MS;
			const stale = !k?.last_pulled || t - Date.parse(k.last_pulled) > MIN_REREAD_MS;
			if (!k?.last_pulled || k.modified !== p.lastModifiedDateTime || (hot && stale)) want.add(p.id);
			// Remember OneNote's timestamp for next time (stored after the read so a failed read is retried).
			if (k && k.modified !== p.lastModifiedDateTime) pendingModified.set(p.id, p.lastModifiedDateTime);
			if (!k) pendingModified.set(p.id, p.lastModifiedDateTime);
		}
		// Only the newest 50 pages per section are listed; pages beyond that are left as they are.
		if (pages.length < 50) {
			const seen = new Set(pages.map((p) => p.id));
			for (const id of known.keys()) if (!seen.has(id)) stmts.push(env.DB.prepare("UPDATE pages SET gone = 1 WHERE page_id = ?").bind(id));
		}
		if (stmts.length) await env.DB.batch(stmts);
	}
	// Pages with unsent changes are read fresh during the push instead.
	return [...want];
}

const pendingModified = new Map<string, string>();

async function applyPull(env: Env, pageId: string, page: ParsedPage): Promise<Item[]> {
	const local = await itemsForPage(env, pageId);
	const changes = mergePage(pageId, local, page);
	const stmts = changes.map((c) => upsertItem(env, c.item));
	const modified = pendingModified.get(pageId);
	stmts.push(env.DB.prepare(
		"UPDATE pages SET title = ?2, content_hash = ?3, last_pulled = ?4, has_todos = ?5, modified = COALESCE(?6, modified) WHERE page_id = ?1",
	).bind(pageId, page.title || "Untitled page", hashTodos(page), now(), page.todos.length ? 1 : 0, modified ?? null));
	await env.DB.batch(stmts);
	pendingModified.delete(pageId);
	const conflicts = changes.filter((c) => c.item.conflictText && !local.find((l) => l.id === c.item.id)?.conflictText);
	if (conflicts.length) await log(env, "conflict", `${conflicts.length} item(s) on "${page.title}" were edited in both places; OneNote's text kept`);
	return itemsForPage(env, pageId);
}

export async function pullPage(env: Env, pageId: string): Promise<Item[]> {
	try {
		return await applyPull(env, pageId, parsePage(await pageContent(env, pageId)));
	} catch (e) {
		if (e instanceof PageGone) {
			await env.DB.prepare("UPDATE pages SET gone = 1 WHERE page_id = ?").bind(pageId).run();
			return [];
		}
		throw e;
	}
}

/** Send the app's pending changes for one page to OneNote. */
/**
 * Write a page's unsent changes. Only one push per page runs at a time (a lock row in D1), because each push
 * re-reads the page and OneNote's ids change after every write. Whoever holds the lock keeps going until
 * nothing is left unsent, so a change made mid-push isn't stranded.
 */
export async function pushPage(env: Env, pageId: string): Promise<void> {
	const t = Date.now();
	const got = await env.DB.prepare("UPDATE pages SET push_lock = ? WHERE page_id = ? AND (push_lock IS NULL OR push_lock < ?)")
		.bind(t + 90_000, pageId, t).run();
	if (!got.meta.changes) return;
	try {
		for (let round = 0; round < 4; round++) {
			await pushOnce(env, pageId, true);
			const left = await env.DB.prepare(
				"SELECT COUNT(*) AS n FROM items WHERE page_id = ? AND deleted = 0 AND (dirty_text = 1 OR dirty_done = 1 OR pending_create = 1)",
			).bind(pageId).first<{ n: number }>();
			if (!left?.n) break;
		}
	} finally {
		await env.DB.prepare("UPDATE pages SET push_lock = NULL WHERE page_id = ?").bind(pageId).run();
	}
}

async function pushOnce(env: Env, pageId: string, retry: boolean): Promise<void> {
	let page: ParsedPage;
	try {
		page = parsePage(await pageContent(env, pageId));
	} catch (e) {
		if (e instanceof PageGone) {
			await env.DB.prepare("UPDATE pages SET gone = 1 WHERE page_id = ?").bind(pageId).run();
			await log(env, "push-skipped", "A page with unsent changes was deleted in OneNote");
			return;
		}
		throw e;
	}
	// Take in anything that changed in OneNote first, so we never write over it blindly.
	const items = await applyPull(env, pageId, page);
	const plan = planPush(page, items);
	if (!plan.commands.length) return;
	// Save the ids we're about to write before writing them, so if we're cut off after OneNote takes the
	// change, the next sync recognises those to-dos as ours instead of adding them a second time.
	if (plan.assigned.size) {
		await env.DB.batch([...plan.assigned].map(([id, dataId]) =>
			env.DB.prepare("UPDATE items SET data_id = ? WHERE id = ? AND data_id IS NULL").bind(dataId, id)));
	}
	const parts = new Map<string, Blob>();
	for (const [name, key] of plan.inkParts) {
		const png = await loadInk(env, key);
		if (png) parts.set(name, new Blob([png], { type: "image/png" }));
	}
	// A picture that's gone from storage: send the text without it.
	const commands = plan.commands.map((c) => ({
		...c,
		content: c.content.replace(/<img src="name:(ink\d+)"[^>]*\/>/g, (m, part: string) => (parts.has(part) ? m : "")),
	}));
	try {
		await patchPage(env, pageId, commands, parts);
	} catch (e) {
		// Most often a target id that moved because the page changed between our read and write: read again and retry once.
		if (retry && !(e instanceof Throttled) && /\b400\b/.test((e as Error).message)) return pushOnce(env, pageId, false);
		throw e;
	}
	const byId = new Map(items.map((i) => [i.id, i]));
	const stmts = plan.covered.map((id) => {
		const it = byId.get(id)!;
		return upsertItem(env, {
			...it, dataId: it.dataId ?? plan.assigned.get(id) ?? null, baseText: it.text, baseDone: it.done,
			dirtyText: false, dirtyDone: false, pendingCreate: false, inkSynced: it.inkKey ? true : it.inkSynced,
		});
	});
	await env.DB.batch(stmts);
	await log(env, "push", `${plan.commands.length} change(s) written to "${page.title}"`);
	// Read it back so we have OneNote's new ids and see exactly what landed.
	await pullPage(env, pageId);
}
