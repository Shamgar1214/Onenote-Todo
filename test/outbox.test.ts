import { readFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";
import vm from "node:vm";
import { describe, expect, it } from "vitest";

// These tests load the real public/app.js (an IIFE) into a vm sandbox with a
// minimal fake DOM, localStorage and fetch, then drive it through its boot
// path: boot() fetches state and flushes the persisted outbox. Seeding
// localStorage with the outbox is exactly what a previous session's
// enqueue() leaves behind, and re-loading with the same storage Map is a
// simulated reload with fresh app state.

const APP_JS = readFileSync(join(dirname(fileURLToPath(import.meta.url)), "..", "public", "app.js"), "utf8");
const STATE = { account: "owner@example.com", lastSync: null, backoffUntil: null, pages: [], log: [] };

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
	private tokens(): string[] {
		return this.el.className.split(/\s+/).filter(Boolean);
	}
	add(...names: string[]) {
		const s = new Set(this.tokens());
		names.forEach((n) => s.add(n));
		this.el.className = [...s].join(" ");
	}
	remove(...names: string[]) {
		this.el.className = this.tokens().filter((t) => !names.includes(t)).join(" ");
	}
	contains(name: string): boolean {
		return this.tokens().includes(name);
	}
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
	private _text = "";

	constructor(public tagName = "div", public id = "") {}

	get textContent(): string {
		return this._text;
	}
	set textContent(v: string) {
		this._text = v;
		if (v === "") this.children = [];
	}
	appendChild<T extends FakeElement>(child: T): T {
		this.children.push(child);
		return child;
	}
	addEventListener(type: string, fn: (e: any) => void) {
		const list = this.handlers.get(type) ?? [];
		list.push(fn);
		this.handlers.set(type, list);
	}
	setAttribute(k: string, v: string) {
		this.attrs.set(k, v);
	}
	getAttribute(k: string): string | null {
		return this.attrs.get(k) ?? null;
	}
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
		if (!el) {
			el = new FakeElement("div", id);
			this.byId.set(id, el);
		}
		return el;
	}
	createElement(tag: string): FakeElement {
		return new FakeElement(tag);
	}
	createTextNode(text: string): FakeElement {
		const el = new FakeElement("#text");
		el.textContent = text;
		return el;
	}
	createElementNS(_ns: string, name: string): FakeElement {
		return new FakeElement(name);
	}
	addEventListener(type: string, fn: (e: any) => void) {
		const list = this.handlers.get(type) ?? [];
		list.push(fn);
		this.handlers.set(type, list);
	}
}

interface FetchCall {
	method: string;
	url: string;
	body: any;
}

interface ResponseLike {
	status: number;
	ok: boolean;
	headers: { get(name: string): string | null };
	json(): Promise<any>;
}

function respond(status: number, body: any, headers: Record<string, string> = {}): ResponseLike {
	return {
		status,
		ok: status >= 200 && status < 300,
		headers: {
			get(name: string) {
				const key = Object.keys(headers).find((h) => h.toLowerCase() === name.toLowerCase());
				return key ? headers[key] : null;
			},
		},
		json: async () => body,
	};
}

type OpHandler = (call: FetchCall) => ResponseLike;

interface FakeTimer {
	ms: number;
	cb: () => void;
	cleared: boolean;
	fired: boolean;
}

interface Harness {
	storage: StorageLike;
	doc: FakeDocument;
	calls: FetchCall[];
	pendingTimers(): FakeTimer[];
	fireTimer(timer: FakeTimer): void;
	el(id: string): FakeElement;
}

function loadApp(storage: StorageLike, opHandler: OpHandler): Harness {
	const doc = new FakeDocument();
	const calls: FetchCall[] = [];
	const timers: FakeTimer[] = [];
	const windowHandlers = new Map<string, Array<(e: any) => void>>();

	const fetchStub = async (url: string, init: any = {}): Promise<ResponseLike> => {
		const call: FetchCall = {
			method: init.method ?? "GET",
			url,
			body: typeof init.body === "string" ? JSON.parse(init.body) : init.body,
		};
		calls.push(call);
		if (call.method === "GET" && url === "/api/state") return respond(200, STATE);
		if (call.method === "POST" && url === "/api/sync") return respond(200, { state: STATE, result: { read: 0, pushed: 0 } });
		return opHandler(call);
	};

	const fakeSetTimeout = (cb: () => void, ms?: number): FakeTimer => {
		const t: FakeTimer = { ms: ms ?? 0, cb, cleared: false, fired: false };
		timers.push(t);
		return t;
	};
	const fakeClear = (t: FakeTimer) => {
		if (t && typeof t === "object") t.cleared = true;
	};
	const fakeSetInterval = (): FakeTimer => ({ ms: 0, cb: () => {}, cleared: false, fired: false });

	const sandbox: any = {};
	sandbox.window = sandbox;
	sandbox.document = doc;
	sandbox.navigator = { onLine: true };
	sandbox.location = { hash: "", origin: "http://localhost", href: "http://localhost/" };
	sandbox.localStorage = storage;
	sandbox.fetch = fetchStub;
	sandbox.crypto = globalThis.crypto;
	sandbox.history = { pushState() {} };
	sandbox.innerWidth = 400;
	sandbox.requestAnimationFrame = () => {};
	sandbox.setTimeout = fakeSetTimeout;
	sandbox.clearTimeout = fakeClear;
	sandbox.setInterval = fakeSetInterval;
	sandbox.clearInterval = fakeClear;
	sandbox.console = console;
	sandbox.addEventListener = (type: string, fn: (e: any) => void) => {
		const list = windowHandlers.get(type) ?? [];
		list.push(fn);
		windowHandlers.set(type, list);
	};

	vm.createContext(sandbox);
	vm.runInContext(APP_JS, sandbox, { filename: "app.js" });

	const pendingTimers = () => timers.filter((t) => !t.cleared && !t.fired);
	return {
		storage,
		doc,
		calls,
		pendingTimers,
		fireTimer(timer: FakeTimer) {
			timer.fired = true;
			timer.cb();
		},
		el: (id) => doc.getElementById(id),
	};
}

const OP1 = { method: "PATCH", url: "/api/items/item-1", body: { done: true } };
const OP2 = { method: "PATCH", url: "/api/items/item-2", body: { text: "Buy milk" } };

function seedOutbox(storage: StorageLike, ops: unknown[]) {
	storage.setItem("outbox", JSON.stringify(ops));
}
function readOutbox(storage: StorageLike): any[] {
	return JSON.parse(storage.getItem("outbox") ?? "[]");
}
function opCalls(h: Harness): FetchCall[] {
	return h.calls.filter((c) => c.url.startsWith("/api/items"));
}
async function settle(ms = 50) {
	await new Promise((r) => setTimeout(r, ms));
}
async function until(fn: () => boolean, what: string) {
	const start = Date.now();
	while (Date.now() - start < 3000) {
		if (fn()) return;
		await new Promise((r) => setTimeout(r, 5));
	}
	throw new Error(`timed out waiting for ${what}`);
}

describe("offline outbox flush", () => {
	it("429 with Retry-After: head op stays queued, flushing stops, and the retry waits the hinted delay", async () => {
		const storage = memoryStorage();
		seedOutbox(storage, [OP1, OP2]);
		let healthy = false;
		const h = loadApp(storage, () => (healthy ? respond(200, {}) : respond(429, { error: "throttled" }, { "Retry-After": "7" })));

		await until(() => opCalls(h).length >= 1, "first flush attempt");
		await settle();
		expect(readOutbox(storage)).toEqual([OP1, OP2]);
		expect(opCalls(h).map((c) => c.url)).toEqual([OP1.url]);
		const retry = h.pendingTimers().find((t) => t.ms === 7000);
		expect(retry).toBeTruthy();

		healthy = true;
		h.fireTimer(retry!);
		await until(() => readOutbox(storage).length === 0, "queue to drain after retry");
		expect(opCalls(h).map((c) => c.url)).toEqual([OP1.url, OP1.url, OP2.url]);
		expect(opCalls(h).map((c) => c.body)).toEqual([OP1.body, OP1.body, OP2.body]);
	});

	it("503 without Retry-After: head op stays queued with bounded, growing backoff", async () => {
		const storage = memoryStorage();
		seedOutbox(storage, [OP1, OP2]);
		const h = loadApp(storage, () => respond(503, { error: "down" }));

		await until(() => opCalls(h).length >= 1, "first flush attempt");
		await settle();
		expect(readOutbox(storage)).toEqual([OP1, OP2]);
		expect(opCalls(h).map((c) => c.url)).toEqual([OP1.url]);
		const first = h.pendingTimers().find((t) => t.ms > 0);
		expect(first).toBeTruthy();
		expect(first!.ms).toBeLessThanOrEqual(60_000);

		h.fireTimer(first!);
		await until(() => opCalls(h).length >= 2, "retry attempt");
		await settle();
		expect(readOutbox(storage)).toEqual([OP1, OP2]);
		expect(opCalls(h).map((c) => c.url)).toEqual([OP1.url, OP1.url]);
		const second = h.pendingTimers().find((t) => t.ms > 0);
		expect(second).toBeTruthy();
		expect(second!.ms).toBeGreaterThan(first!.ms);
		expect(second!.ms).toBeLessThanOrEqual(60_000);
	});

	it("network failure: op stays queued", async () => {
		const storage = memoryStorage();
		seedOutbox(storage, [OP1, OP2]);
		const h = loadApp(storage, () => {
			throw new TypeError("Failed to fetch");
		});

		await until(() => opCalls(h).length >= 1, "first flush attempt");
		await settle();
		expect(readOutbox(storage)).toEqual([OP1, OP2]);
		expect(opCalls(h).map((c) => c.url)).toEqual([OP1.url]);
	});

	it("reload: a queued edit in persisted storage drains in order once the service recovers", async () => {
		const storage = memoryStorage();
		seedOutbox(storage, [OP1, OP2]);

		const first = loadApp(storage, () => respond(429, { error: "throttled" }, { "Retry-After": "7" }));
		await until(() => opCalls(first).length >= 1, "first-session flush attempt");
		await settle();
		expect(readOutbox(storage)).toEqual([OP1, OP2]);

		// Fresh app state (new sandbox/DOM), same localStorage backing.
		const second = loadApp(storage, () => respond(200, {}));
		await until(() => readOutbox(storage).length === 0, "queue to drain after reload");
		expect(opCalls(second).map((c) => [c.method, c.url, c.body])).toEqual([
			[OP1.method, OP1.url, OP1.body],
			[OP2.method, OP2.url, OP2.body],
		]);
	});

	it("400 permanent: op is dropped via the toast path and later ops still flush", async () => {
		const storage = memoryStorage();
		const BAD = { method: "PATCH", url: "/api/items/item-bad", body: { done: true } };
		seedOutbox(storage, [BAD, OP2]);
		const h = loadApp(storage, (call) => (call.url === BAD.url ? respond(400, { error: "bad change" }) : respond(200, {})));

		await until(() => readOutbox(storage).length === 0, "queue to drain");
		expect(opCalls(h).map((c) => c.url)).toEqual([BAD.url, OP2.url]);
		expect(h.el("toast").textContent).toContain("Couldn't save a change: bad change");
	});

	it("401 signed-out: op is retained and sign-in is shown", async () => {
		const storage = memoryStorage();
		seedOutbox(storage, [OP1, OP2]);
		const h = loadApp(storage, () => respond(401, { error: "signed-out" }));

		await until(() => opCalls(h).length >= 1, "first flush attempt");
		await settle();
		expect(readOutbox(storage)).toEqual([OP1, OP2]);
		expect(opCalls(h).map((c) => c.url)).toEqual([OP1.url]);
		expect(h.el("signin").hidden).toBe(false);
	});
});
