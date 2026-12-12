import { describe, expect, it } from "vitest";
import { anchorFor, mergePage, planPush, targetOf, type Item } from "../src/merge";
import { parsePage, type ParsedPage } from "../src/parse";

function page(rows: { text: string; done?: boolean; id?: string; dataId?: string; heading?: string }[], headings: string[] = ["To do"]): ParsedPage {
	let html = "<html><head><title>P</title></head><body><div>";
	let n = 1;
	let current = "";
	for (const r of rows) {
		const h = r.heading ?? "To do";
		if (h !== current) {
			html += `<h1 id="h:${h}">${h}</h1>`;
			current = h;
		}
		html += `<p id="${r.id ?? "p:" + n++}" data-tag="${r.done ? "to-do:completed" : "to-do"}"${r.dataId ? ` data-id="${r.dataId}"` : ""}>${r.text}</p>`;
	}
	for (const h of headings) if (!rows.some((r) => (r.heading ?? "To do") === h)) html += `<h1 id="h:${h}">${h}</h1>`;
	return parsePage(html + "</div></body></html>");
}

function item(over: Partial<Item>): Item {
	return {
		id: crypto.randomUUID(), pageId: "pg", dataId: null, genId: null, text: "", done: false, heading: "To do", position: 0,
		baseText: "", baseDone: false, dirtyText: false, dirtyDone: false, pendingCreate: false, conflictText: null,
		deleted: false, inkKey: null, inkSynced: false, ...over,
	};
}

describe("mergePage", () => {
	it("adds new OneNote to-dos to the app", () => {
		const ch = mergePage("pg", [], page([{ text: "A" }, { text: "B", done: true }]));
		expect(ch.map((c) => [c.kind, c.item.text, c.item.done])).toEqual([["insert", "A", false], ["insert", "B", true]]);
	});

	it("takes a OneNote tick when the app didn't change that item", () => {
		const l = item({ text: "A", baseText: "A", genId: "p:1" });
		const ch = mergePage("pg", [l], page([{ text: "A", done: true }]));
		expect(ch[0]).toMatchObject({ kind: "update", item: { done: true, baseDone: true } });
	});

	it("keeps an app tick that OneNote hasn't seen yet", () => {
		const l = item({ text: "A", baseText: "A", done: true, dirtyDone: true, genId: "p:1" });
		const ch = mergePage("pg", [l], page([{ text: "A" }]));
		const u = ch.find((c) => c.item.id === l.id);
		expect(u?.item ?? l).toMatchObject({ done: true, dirtyDone: true });
	});

	it("matches by our data-id even when the text and OneNote's id changed", () => {
		const l = item({ text: "Old", baseText: "Old", dataId: "td-9", genId: "p:old" });
		const ch = mergePage("pg", [l], page([{ text: "New words", dataId: "td-9", id: "p:new" }]));
		expect(ch).toHaveLength(1);
		expect(ch[0]).toMatchObject({ kind: "update", item: { id: l.id, text: "New words", genId: "p:new" } });
	});

	it("both sides edited the text: OneNote wins, the app's words are kept aside", () => {
		const l = item({ text: "Mine", baseText: "Orig", dirtyText: true, dataId: "td-1" });
		const ch = mergePage("pg", [l], page([{ text: "Theirs", dataId: "td-1" }]));
		expect(ch[0].item).toMatchObject({ text: "Theirs", conflictText: "Mine", dirtyText: false });
	});

	it("deleted in OneNote and untouched in the app: removed", () => {
		const l = item({ text: "Gone", baseText: "Gone", genId: "p:5" });
		const ch = mergePage("pg", [l], page([]));
		expect(ch[0]).toMatchObject({ kind: "delete" });
	});

	it("deleted in OneNote but edited in the app: written back", () => {
		const l = item({ text: "Edited", baseText: "Gone", dirtyText: true, genId: "p:5" });
		const ch = mergePage("pg", [l], page([]));
		expect(ch[0]).toMatchObject({ kind: "update", item: { pendingCreate: true } });
	});

	it("leaves app-made items that haven't been written yet alone", () => {
		const l = item({ text: "New", pendingCreate: true });
		expect(mergePage("pg", [l], page([]))).toEqual([]);
	});
});

describe("planPush", () => {
	it("replaces only the changed paragraph, by OneNote's current id, and adopts it with a data-id", () => {
		const p = page([{ text: "A", id: "p:{x}{1}" }, { text: "B", id: "p:{x}{2}" }]);
		const l = item({ text: "B", baseText: "B", done: true, dirtyDone: true });
		const plan = planPush(p, [l]);
		expect(plan.commands).toHaveLength(1);
		expect(plan.commands[0].target).toBe("p:{x}{2}");
		expect(plan.commands[0].action).toBe("replace");
		expect(plan.commands[0].content).toMatch(/^<p data-tag="to-do:completed" data-id="td-[0-9a-f-]+">B<\/p>$/);
		expect(plan.assigned.get(l.id)).toBeTruthy();
	});

	it("inserts new to-dos after the last one under their heading, in order", () => {
		const p = page([{ text: "A", id: "p:1" }, { text: "Z", id: "p:9", heading: "Later" }], ["To do", "Later"]);
		const a = item({ text: "N1", pendingCreate: true, position: 1 });
		const b = item({ text: "N2", pendingCreate: true, position: 2 });
		const plan = planPush(p, [b, a]);
		expect(plan.commands.map((c) => [c.target, c.action, c.content.includes("N1") ? "N1" : "N2"])).toEqual([
			["p:1", "insert", "N2"],
			["p:1", "insert", "N1"],
		]);
	});

	it("puts a new to-do under an empty heading, or at the end of the page", () => {
		const p = page([{ text: "A", id: "p:1" }], ["To do", "Empty"]);
		expect(anchorFor(p, "Empty")).toEqual({ target: "h:Empty", action: "insert" });
		expect(anchorFor(p, "Nowhere")).toEqual({ target: "body", action: "append" });
	});

	it("attaches the handwriting picture as a multipart image", () => {
		const p = page([]);
		const plan = planPush(p, [item({ text: "Buy dog food", pendingCreate: true, inkKey: "ink/abc.png", heading: "" })]);
		expect(plan.commands[0].content).toContain('<img src="name:ink0"');
		expect(plan.inkParts.get("ink0")).toBe("ink/abc.png");
	});

	it("targets our own data-id when OneNote gave no generated id", () => {
		expect(targetOf({ genId: null, dataId: "td-1" })).toBe("#td-1");
		expect(targetOf({ genId: "p:9", dataId: "td-1" })).toBe("p:9");
		expect(targetOf({ genId: null, dataId: null })).toBeNull();
	});

	it("recognises a to-do it already wrote when the bookkeeping after the write was lost", () => {
		const p = page([{ text: "Call Mom", dataId: "td-x" }]);
		const local = item({ text: "Call Mom", dataId: "td-x", pendingCreate: true });
		const changes = mergePage("pg", [local], p);
		expect(changes.filter((c) => c.kind === "insert")).toHaveLength(0);
		expect(changes[0].item.pendingCreate).toBe(false);
		expect(planPush(p, changes.map((c) => c.item)).commands).toHaveLength(0);
	});
});
