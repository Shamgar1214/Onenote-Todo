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
	target = "";
	open = false;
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
	showModal() { this.open = true; }
	close() { this.open = false; }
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
	dispatch(type: string, event?: object): void;
	location: { href: string };
}

function loadApp(storage: StorageLike, opHandler: OpHandler, options: {
	state?: () => ResponseLike;
	sync?: () => ResponseLike;
	session?: StorageLike;
	hash?: string;
} = {}): Harness {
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
		if (call.method === "GET" && url === "/api/state") return options.state?.() ?? respond(200, STATE);
		if (call.method === "POST" && url === "/api/sync") return options.sync?.() ?? respond(200, { state: STATE, result: { read: 0, pushed: 0 } });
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
	sandbox.location = { hash: options.hash ?? "", origin: "http://localhost", href: "http://localhost/", replace(url: string) { this.href = url; } };
	sandbox.sessionStorage = options.session ?? memoryStorage();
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
		dispatch(type, event = {}) { for (const fn of windowHandlers.get(type) ?? []) fn(event); },
		location: sandbox.location,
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
		expect(h.el("app").hidden).toBe(true);
		expect(h.el("signTitle").textContent).toBe("You’re signed out");
		expect(h.el("login").textContent).toBe("Sign back in");
		expect(h.el("login").target).toBe("_blank");
	});
});

describe("signing back in", () => {
	it("the login tab never flushes edits and the original tab restores the draft for the same account", async () => {
		const storage = memoryStorage(), session = memoryStorage();
		seedOutbox(storage, [OP1]);
		let account = STATE.account;
		let accepted = false;
		const h = loadApp(storage, () => accepted ? respond(200, {}) : respond(401, {}), {
			state: () => account ? respond(200, { ...STATE, account }) : respond(401, {}),
		});
		h.el("newText").value = "unfinished";
		h.el("inkText").value = "pen draft";
		h.el("inkSheet").showModal();
		await until(() => h.el("app").hidden, "privacy screen");
		expect(h.el("inkSheet").open).toBe(false);
		const start = loadApp(storage, () => respond(500, {}), { session, hash: h.el("login").href.slice(1) });
		expect(start.location.href).toBe("/auth/login");
		expect(start.calls).toHaveLength(0);
		const back = loadApp(storage, () => respond(500, {}), { session });
		await until(() => back.el("signTitle").textContent === "You’re signed in", "login callback");
		expect(back.calls.map(c => c.url)).toEqual(["/api/state"]);
		expect(readOutbox(storage)).toEqual([OP1]);
		account = "other@example.invalid";
		h.dispatch("focus");
		await settle();
		expect(h.el("app").hidden).toBe(true);
		expect(opCalls(h)).toHaveLength(1);
		account = STATE.account;
		accepted = true;
		h.dispatch("focus");
		await until(() => !h.el("app").hidden && !readOutbox(storage).length, "same-account recovery");
		expect(opCalls(h)).toHaveLength(2);
		expect(h.el("newText").value).toBe("unfinished");
		expect(h.el("inkSheet").open).toBe(true);
		expect(h.el("inkText").value).toBe("pen draft");
	});

	it("the Microsoft sync failure stays signed out until a new login returns", async () => {
		let expired = true;
		const h = loadApp(memoryStorage(), () => respond(500, {}), {
			sync: () => respond(200, { state: STATE, result: { error: expired ? "Not signed in to Microsoft" : null } }),
		});
		await until(() => h.el("app").hidden, "Microsoft sign-out");
		h.dispatch("focus");
		await settle();
		expect(h.el("app").hidden).toBe(true);
		expired = false;
		h.dispatch("storage", { key: "todo-signed-in", newValue: "1" });
		await until(() => !h.el("app").hidden, "verified login");
	});

	it("an Access login page is never acknowledged as a successful write", async () => {
		const storage = memoryStorage();
		seedOutbox(storage, [OP1, OP2]);
		const login = { ...respond(200, {}, { "Content-Type": "text/html" }), text: async () => "<title>Sign in · Cloudflare Access</title>" };
		const h = loadApp(storage, () => login);
		await until(() => h.el("app").hidden, "login response");
		expect(readOutbox(storage)).toEqual([OP1, OP2]);
		expect(opCalls(h)).toHaveLength(1);
	});

	it("a cold start without a connection can retry without losing the outbox", async () => {
		const storage = memoryStorage();
		seedOutbox(storage, [OP1]);
		let online = false;
		const h = loadApp(storage, () => respond(200, {}), {
			state() { if (!online) throw new TypeError("Failed to fetch"); return respond(200, STATE); },
		});
		await until(() => h.el("connectionText").textContent.includes("Can’t connect"), "offline warning");
		expect(readOutbox(storage)).toEqual([OP1]);
		expect(h.el("connection").hidden).toBe(false);
		online = true;
		h.el("tryAgain").handlers.get("click")![0]({});
		await until(() => readOutbox(storage).length === 0, "successful retry");
		expect(h.el("connection").hidden).toBe(true);
		expect(opCalls(h)).toHaveLength(1);
	});
});
