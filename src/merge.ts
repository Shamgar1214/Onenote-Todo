/**
 * Two-way merge between the app's items and the to-dos on a OneNote page.
 * Pure functions: no I/O, so the rules are unit-tested.
 *
 * Rules (from the design doc):
 * - Each field is compared against the last synced value ("base"). If only one side changed it, that side wins.
 * - Done/undone can't truly conflict (it's a boolean): if both changed it, they changed it the same way.
 * - Both sides changed the text: OneNote wins, and the app's text is kept on the item as `conflictText`.
 * - Gone from OneNote but edited in the app: the edit wins and the item is written back.
 * - Gone from OneNote and not edited: removed from the app (soft delete).
 */
import { newTodoHtml, rewriteTodo, type ParsedPage, type TodoBlock } from "./parse";

export interface Item {
	id: string;
	pageId: string;
	dataId: string | null;
	genId: string | null;
	text: string;
	done: boolean;
	heading: string;
	position: number;
	baseText: string;
	baseDone: boolean;
	dirtyText: boolean;
	dirtyDone: boolean;
	/** Made in the app and not yet written to OneNote. */
	pendingCreate: boolean;
	conflictText: string | null;
	deleted: boolean;
	/** Key of a handwriting picture (stored in D1), if the to-do was written by hand and the ink is kept. */
	inkKey: string | null;
	/** True once the ink picture is on the OneNote page. */
	inkSynced: boolean;
}

export type Change = { kind: "update" | "insert" | "delete"; item: Item };

const norm = (s: string) => s.replace(/\s+/g, " ").trim().toLowerCase();

export function newDataId(): string {
	return "td-" + crypto.randomUUID();
}

/** Find which remote block each local item corresponds to. */
export function matchItems(local: Item[], remote: TodoBlock[]): { pairs: [Item, TodoBlock][]; unmatchedLocal: Item[]; unmatchedRemote: TodoBlock[] } {
	const pairs: [Item, TodoBlock][] = [];
	const freeRemote = new Set(remote);
	const freeLocal = new Set(local.filter((i) => !i.deleted));
	const take = (pred: (l: Item, r: TodoBlock) => boolean) => {
		for (const l of [...freeLocal]) {
			for (const r of freeRemote) {
				if (pred(l, r)) {
					pairs.push([l, r]);
					freeLocal.delete(l);
					freeRemote.delete(r);
					break;
				}
			}
		}
	};
	take((l, r) => !!l.dataId && l.dataId === r.dataId);
	take((l, r) => !!l.genId && l.genId === r.genId && !r.dataId);
	take((l, r) => !r.dataId && norm(l.baseText) === norm(r.text) && l.heading === r.heading);
	take((l, r) => !r.dataId && norm(l.baseText) === norm(r.text));
	return { pairs, unmatchedLocal: [...freeLocal], unmatchedRemote: [...freeRemote] };
}

export function mergePage(pageId: string, local: Item[], page: ParsedPage): Change[] {
	const { pairs, unmatchedLocal, unmatchedRemote } = matchItems(local, page.todos);
	const changes: Change[] = [];
	for (const [l, r] of pairs) {
		const it: Item = { ...l, genId: r.genId, dataId: r.dataId ?? l.dataId, heading: r.heading, position: r.index, pendingCreate: false };
		// done
		if (!l.dirtyDone) {
			it.done = r.done;
			it.baseDone = r.done;
		} else if (r.done !== l.baseDone) {
			// OneNote moved too; for a boolean that means both landed on the same value.
			it.done = r.done;
			it.baseDone = r.done;
			it.dirtyDone = false;
		}
		// text
		if (!l.dirtyText) {
			it.text = r.text;
			it.baseText = r.text;
		} else if (norm(r.text) === norm(l.text)) {
			it.text = r.text;
			it.baseText = r.text;
			it.dirtyText = false;
		} else if (norm(r.text) !== norm(l.baseText)) {
			it.conflictText = l.text;
			it.text = r.text;
			it.baseText = r.text;
			it.dirtyText = false;
		}
		if (JSON.stringify(it) !== JSON.stringify(l)) changes.push({ kind: "update", item: it });
	}
	for (const r of unmatchedRemote) {
		changes.push({
			kind: "insert",
			item: {
				id: crypto.randomUUID(), pageId, dataId: r.dataId, genId: r.genId, text: r.text, done: r.done,
				heading: r.heading, position: r.index, baseText: r.text, baseDone: r.done,
				dirtyText: false, dirtyDone: false, pendingCreate: false, conflictText: null, deleted: false,
				inkKey: null, inkSynced: false,
			},
		});
	}
	for (const l of unmatchedLocal) {
		if (l.pendingCreate) continue;
		if (l.dirtyText || l.dirtyDone) {
			// Edited in the app but gone from OneNote: the edit wins, write it back.
			changes.push({ kind: "update", item: { ...l, pendingCreate: true, genId: null } });
		} else {
			changes.push({ kind: "delete", item: { ...l, deleted: true } });
		}
	}
	return changes;
}

export interface PatchCommand {
	target: string;
	action: "replace" | "insert" | "append";
	position?: "before" | "after";
	content: string;
}

export interface PushPlan {
	commands: PatchCommand[];
	/** Items whose dataId was assigned for this push, and ink parts to attach (name -> ink key). */
	assigned: Map<string, string>;
	inkParts: Map<string, string>;
	/** Items the plan covers (to clear their dirty flags once the PATCH succeeds). */
	covered: string[];
}

/**
 * Plan one PATCH for a page: rewrite changed to-dos in place, insert new ones under their heading.
 * `page` must come from a fresh GET with includeIDs=true, since OneNote's generated ids change after edits.
 */
export function planPush(page: ParsedPage, items: Item[]): PushPlan {
	const commands: PatchCommand[] = [];
	const assigned = new Map<string, string>();
	const inkParts = new Map<string, string>();
	const covered: string[] = [];
	const dirty = items.filter((i) => !i.deleted && (i.dirtyDone || i.dirtyText || i.pendingCreate));
	const { pairs } = matchItems(dirty.filter((i) => !i.pendingCreate), page.todos);
	for (const [l, r] of pairs) {
		const target = targetOf(r);
		if (!target) continue;
		const dataId = l.dataId ?? newDataId();
		if (!l.dataId) assigned.set(l.id, dataId);
		commands.push({
			target,
			action: "replace",
			content: rewriteTodo(r.raw, { done: l.done, dataId, text: l.dirtyText ? l.text : undefined }),
		});
		covered.push(l.id);
	}
	// New to-dos: group by where they go, insert in reverse so the final order matches the app's.
	const creates = dirty.filter((i) => i.pendingCreate).sort((a, b) => a.position - b.position);
	const byAnchor = new Map<string, Item[]>();
	for (const c of creates) {
		const anchor = anchorFor(page, c.heading);
		const k = JSON.stringify(anchor);
		byAnchor.set(k, [...(byAnchor.get(k) ?? []), c]);
	}
	for (const [k, list] of byAnchor) {
		const anchor = JSON.parse(k) as { target: string; action: "insert" | "append" };
		const ordered = anchor.action === "insert" ? [...list].reverse() : list;
		for (const c of ordered) {
			const dataId = c.dataId ?? newDataId();
			if (!c.dataId) assigned.set(c.id, dataId);
			let content = newTodoHtml({ text: c.text, dataId, done: c.done });
			if (c.inkKey) {
				const part = "ink" + inkParts.size;
				inkParts.set(part, c.inkKey);
				content += `<img src="name:${part}" alt="Handwritten: ${escapeAttr(c.text)}" width="240" />`;
			}
			commands.push(anchor.action === "insert"
				? { target: anchor.target, action: "insert", position: "after", content }
				: { target: anchor.target, action: "append", content });
			covered.push(c.id);
		}
	}
	return { commands, assigned, inkParts, covered };
}

function escapeAttr(s: string) {
	return s.replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;");
}

/** Where a new to-do under `heading` goes: after the last to-do under it, else after the heading, else the end of the page. */
/** OneNote's generated id when the page has one, else our own data-id (targeted as "#data-id"). */
export function targetOf(t: { genId: string | null; dataId?: string | null }): string | null {
	return t.genId ?? (t.dataId ? "#" + t.dataId : null);
}

export function anchorFor(page: ParsedPage, heading: string): { target: string; action: "insert" | "append" } {
	const under = page.todos.filter((t) => t.heading === heading && targetOf(t));
	if (under.length) return { target: targetOf(under[under.length - 1])!, action: "insert" };
	const h = [...page.headings].reverse().find((x) => x.text === heading && x.genId);
	if (heading && h) return { target: h.genId!, action: "insert" };
	return { target: "body", action: "append" };
}
