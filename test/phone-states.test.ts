import { readFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";
import vm from "node:vm";
import { describe, expect, it } from "vitest";

// Phone status labels: loads the real public/app.js into a vm sandbox with a
// fake DOM (same pattern as test/outbox.test.ts), seeds localStorage with
// synthetic state/outbox/page cache, and drives one status per scenario:
//   offline  - navigator.onLine=false, one queued edit, API unreachable
//   waiting  - online, one queued edit held in the outbox, item unsent
//   conflict - online, empty outbox, an item carrying conflictText
//   synced   - online, nothing queued, no conflict (control)
// Each label must be a distinct string, appear only in its own state, and be
// readable from the words alone. No real notebook data anywhere.

const APP_JS = readFileSync(join(dirname(fileURLToPath(import.meta.url)), "..", "public", "app.js"), "utf8");

interface StorageLike {
	getItem(k: string): string | null;
	setItem(k: string, v: string): void;
	removeItem(k: string): void;
	clear(): void;
}
function memoryStorage(backing = new Map<string, string>()): StorageLike {
	return {
		getItem: (k) => backing.get(k) ?? null,
		setItem: (k, v) => void backing.set(k, v),
		removeItem: (k) => void backing.delete(k),
		clear: () => backing.clear(),
	};
}

class FakeClassList {
	constructor(private el: FakeElement) {}
	private tokens(): string[] { return this.el.className.split(/\s+/).filter(Boolean); }
	add(...names: string[]) { const s = new Set(this.tokens()); names.forEach((n) => s.add(n)); this.el.className = [...s].join(" "); }
	remove(...names: string[]) { this.el.className = this.tokens().filter((t) => !names.includes(t)).join(" "); }
	contains(name: string): boolean { return this.tokens().includes(name); }
}

class FakeElement {
	children: FakeElement[] = [];
	className = "";
	hidden = false;
	dataset: Record<string, string> = {};
	style: Record<string, string> = {};
	value = "";
	checked = false;
	disabled = false;
	type = "";
	href = "";
	attrs = new Map<string, string>();
	handlers = new Map<string, Array<(e: any) => void>>();
	classList = new FakeClassList(this);
	innerHTML = "";
	private _text = "";
	constructor(public tagName = "div", public id = "") {}
	get textContent(): string { return this._text; }
	set textContent(v: string) { this._text = v; if (v === "") this.children = []; }
	appendChild<T extends FakeElement>(child: T): T { this.children.push(child); return child; }
	addEventListener(type: string, fn: (e: any) => void) { const l = this.handlers.get(type) ?? []; l.push(fn); this.handlers.set(type, l); }
	setAttribute(k: string, v: string) { this.attrs.set(k, v); }
	showModal() {}
	close() {}
	focus() {}
	blur() {}
}

class FakeDocument {
	hidden = false;
	byId = new Map<string, FakeElement>();
	handlers = new Map<string, Array<(e: any) => void>>();
	getElementById(id: string): FakeElement {
		let el = this.byId.get(id);
		if (!el) { el = new FakeElement("div", id); this.byId.set(id, el); }
		return el;
	}
	createElement(tag: string): FakeElement { return new FakeElement(tag); }
	createTextNode(text: string): FakeElement { const e = new FakeElement("#text"); e.textContent = text; return e; }
	createElementNS(_ns: string, _name: string): FakeElement { return new FakeElement("svg"); }
	addEventListener(type: string, fn: (e: any) => void) { const l = this.handlers.get(type) ?? []; l.push(fn); this.handlers.set(type, l); }
	setAttribute() {}
}

interface ResponseLike { status: number; ok: boolean; headers: { get(name: string): string | null }; json(): Promise<any> }
function respond(status: number, body: any): ResponseLike {
	return { status, ok: status >= 200 && status < 300, headers: { get: () => null }, json: async () => body };
}

interface Scenario {
	online: boolean;
	outbox: unknown[];
	items: any[];
	unsentCount: number;
	apiFail?: boolean;
	holdOps?: boolean;
}

function loadScenario(sc: Scenario) {
	const storage = memoryStorage();
	const pageRow = { page_id: "p1", title: "Groceries (synthetic)", web_url: "https://example.invalid/p", last_pulled: null, hidden: 0, section: "Fixture", notebook: "Synthetic Notebook", open_count: 2, unsent: sc.unsentCount };
	const STATE = { account: "synthetic@example.invalid", lastSync: new Date().toISOString(), backoffUntil: null, inkReader: false, pages: [pageRow], log: [] };
	const pagePayload = { page: { page_id: "p1", title: "Groceries (synthetic)", web_url: "https://example.invalid/p", last_pulled: null }, items: sc.items };
	storage.setItem("state", JSON.stringify(STATE));
	storage.setItem("outbox", JSON.stringify(sc.outbox));
	storage.setItem("page:p1", JSON.stringify(pagePayload));

	const doc = new FakeDocument();
	const fetchStub = async (url: string, init: any = {}): Promise<ResponseLike> => {
		const method = init.method ?? "GET";
		if (sc.apiFail) throw new TypeError("Failed to fetch");
		if (method === "GET" && url === "/api/state") return respond(200, STATE);
		if (method === "POST" && url === "/api/sync") return respond(200, { state: STATE, result: { read: 0, pushed: 0 } });
		if (method === "GET" && url === "/api/pages/p1") return respond(200, pagePayload);
		if (url.startsWith("/api/items")) {
			if (sc.holdOps) return new Promise<ResponseLike>(() => {});
			return respond(200, {});
		}
		return respond(404, { error: "synthetic stub" });
	};
	const sandbox: any = {};
	sandbox.window = sandbox;
	sandbox.document = doc;
	sandbox.navigator = { onLine: sc.online };
	sandbox.location = { hash: "#/page/p1", origin: "http://localhost", href: "http://localhost/" };
	sandbox.localStorage = storage;
	sandbox.fetch = fetchStub;
	sandbox.crypto = globalThis.crypto;
	sandbox.history = { pushState() {} };
	sandbox.innerWidth = 390;
	sandbox.requestAnimationFrame = () => {};
	sandbox.setTimeout = () => ({});
	sandbox.clearTimeout = () => {};
	sandbox.setInterval = () => ({});
	sandbox.clearInterval = () => {};
	sandbox.console = console;
	sandbox.addEventListener = () => {};
	vm.createContext(sandbox);
	vm.runInContext(APP_JS, sandbox, { filename: "app.js" });
	return { doc, storage, el: (id: string) => doc.getElementById(id) };
}

function collectText(e: FakeElement): string {
	return e.textContent + e.children.map(collectText).join(" ");
}
async function until(fn: () => boolean, what: string) {
	const start = Date.now();
	while (Date.now() - start < 3000) {
		if (fn()) return;
		await new Promise((r) => setTimeout(r, 5));
	}
	throw new Error(`timed out waiting for ${what}`);
}

const OP = { method: "PATCH", url: "/api/items/item-1", body: { done: true } };
const plain = (id: string, text: string, extra: object = {}) => ({ id, text, done: false, heading: "Today", position: 1, conflictText: null, unsent: false, ink: null, ...extra });

const OFFLINE_LABEL = "Offline: no connection";
const WAITING_LABEL = "Waiting to sync:";
const CONFLICT_LABEL = "Conflict: changed in both places";

async function chipAfter(sc: Scenario, pred: (chip: string) => boolean) {
	const h = loadScenario(sc);
	await until(() => pred(h.el("syncChip").textContent), "expected chip text");
	return h;
}

describe("phone sync status labels", () => {
	it("offline, waiting, conflict and synced labels are distinct and state-exclusive", async () => {
		const offline = await chipAfter(
			{ online: false, apiFail: true, outbox: [OP], unsentCount: 1, items: [plain("item-1", "Buy milk (synthetic)", { done: true, unsent: true }), plain("item-2", "Renew library books (synthetic)", { position: 2 })] },
			(t) => t.startsWith(OFFLINE_LABEL),
		);
		const waiting = await chipAfter(
			{ online: true, holdOps: true, outbox: [OP], unsentCount: 1, items: [plain("item-1", "Buy milk (synthetic)", { unsent: true }), plain("item-2", "Renew library books (synthetic)", { position: 2 })] },
			(t) => t.startsWith(WAITING_LABEL),
		);
		const conflict = await chipAfter(
			{ online: true, outbox: [], unsentCount: 0, items: [plain("item-1", "Buy milk (synthetic)"), plain("item-2", "Renew library books (synthetic)", { position: 2, conflictText: "Renew the library books please (synthetic mine)" })] },
			(t) => t.startsWith(CONFLICT_LABEL),
		);
		const synced = await chipAfter(
			{ online: true, outbox: [], unsentCount: 0, items: [plain("item-1", "Buy milk (synthetic)"), plain("item-2", "Renew library books (synthetic)", { position: 2 })] },
			(t) => t.startsWith("Synced with OneNote"),
		);

		const labels = [offline, waiting, conflict, synced].map((h) => h.el("syncChip").textContent);
		expect(new Set(labels).size).toBe(4);
		expect(labels[0]).toBe("Offline: no connection · 1 change(s) saved on this phone");
		expect(labels[1]).toBe("Waiting to sync: 1 change(s) not in OneNote yet");
		expect(labels[2]).toBe("Conflict: changed in both places (1)");
		expect(labels[3]).toContain("Synced with OneNote");

		// Each of the three labels appears only in its own state.
		for (const [chip, own] of [[labels[0], OFFLINE_LABEL], [labels[1], WAITING_LABEL], [labels[2], CONFLICT_LABEL]] as const) {
			expect(chip).toContain(own);
			for (const other of [OFFLINE_LABEL, WAITING_LABEL, CONFLICT_LABEL]) {
				if (other !== own) expect(chip).not.toContain(other);
			}
		}
		expect(labels[3]).not.toContain(OFFLINE_LABEL);
		expect(labels[3]).not.toContain(WAITING_LABEL);
		expect(labels[3]).not.toContain(CONFLICT_LABEL);

		// Distinct chip styling hooks per state.
		expect(offline.el("syncChip").className).toBe("sync-chip offline");
		expect(waiting.el("syncChip").className).toBe("sync-chip waiting");
		expect(conflict.el("syncChip").className).toBe("sync-chip conflict");
		expect(synced.el("syncChip").className).toBe("sync-chip");

		// The page-view chip mirrors the groups chip.
		for (const h of [offline, waiting, conflict, synced]) {
			expect(h.el("syncChipPage").textContent).toBe(h.el("syncChip").textContent);
			expect(h.el("syncChipPage").className).toBe(h.el("syncChip").className);
		}
	});

	it("per-item labels name their state", async () => {
		const offline = await chipAfter(
			{ online: false, apiFail: true, outbox: [OP], unsentCount: 1, items: [plain("item-1", "Buy milk (synthetic)", { done: true, unsent: true })] },
			(t) => t.startsWith(OFFLINE_LABEL),
		);
		expect(collectText(offline.el("items"))).toContain("Offline: not in OneNote yet");
		expect(collectText(offline.el("items"))).not.toContain(WAITING_LABEL);

		const waiting = await chipAfter(
			{ online: true, holdOps: true, outbox: [OP], unsentCount: 1, items: [plain("item-1", "Buy milk (synthetic)", { unsent: true })] },
			(t) => t.startsWith(WAITING_LABEL),
		);
		expect(collectText(waiting.el("items"))).toContain("Waiting to sync: not in OneNote yet");

		const conflict = await chipAfter(
			{ online: true, outbox: [], unsentCount: 0, items: [plain("item-2", "Renew library books (synthetic)", { conflictText: "Renew the library books please (synthetic mine)" })] },
			(t) => t.startsWith(CONFLICT_LABEL),
		);
		expect(collectText(conflict.el("items"))).toContain("Conflict: changed in both places. OneNote's words kept; yours were:");
	});

	it("groups list badges pages with unsent edits from the existing unsent count", async () => {
		const waiting = await chipAfter(
			{ online: true, holdOps: true, outbox: [OP], unsentCount: 2, items: [plain("item-1", "Buy milk (synthetic)", { unsent: true })] },
			(t) => t.startsWith(WAITING_LABEL),
		);
		expect(collectText(waiting.el("groupList"))).toContain("2 waiting");

		const synced = await chipAfter(
			{ online: true, outbox: [], unsentCount: 0, items: [plain("item-1", "Buy milk (synthetic)")] },
			(t) => t.startsWith("Synced with OneNote"),
		);
		expect(collectText(synced.el("groupList"))).not.toContain("waiting");
	});
});
