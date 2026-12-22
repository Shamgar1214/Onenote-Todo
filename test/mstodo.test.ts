/**
 * Microsoft To Do tools and the sign-in scope handling, against dev/mock-graph.mjs and a SQLite stand-in for D1.
 */
import { spawn, type ChildProcess } from "node:child_process";
import { readFileSync } from "node:fs";
import { DatabaseSync } from "node:sqlite";
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { InMemoryTransport } from "@modelcontextprotocol/sdk/inMemory.js";
import { afterAll, afterEach, beforeAll, beforeEach, describe, expect, it, vi } from "vitest";
import { buildServer } from "../src/mcp";
import { BASE_SCOPES, CONTACTS_SCOPE, SCOPES, graph, hasContactsScope, hasTasksScope, saveTokens, signInScopes } from "../src/graph";
import { encrypt } from "../src/crypto";
import type { Env } from "../src/env";

const MOCK = "http://127.0.0.1:8799";

/** Just enough of D1 for these tests. */
function fakeD1(): D1Database {
	const db = new DatabaseSync(":memory:");
	db.exec(readFileSync(new URL("../migrations/0001_init.sql", import.meta.url), "utf8"));
	const stmt = (sql: string, args: unknown[] = []): any => ({
		bind: (...a: unknown[]) => stmt(sql, a),
		first: async (col?: string) => {
			const r = db.prepare(sql).get(...(args as any[])) as any;
			return r === undefined ? null : col ? r[col] : r;
		},
		all: async () => ({ results: db.prepare(sql).all(...(args as any[])) }),
		run: async () => { db.prepare(sql).run(...(args as any[])); return { success: true }; },
	});
	return { prepare: (sql: string) => stmt(sql), batch: async (s: any[]) => Promise.all(s.map((x) => x.run())) } as unknown as D1Database;
}

function makeEnv(): Env {
	return {
		DB: fakeD1(), ASSETS: {} as Fetcher, PUBLIC_URL: "https://app.example", ALLOWED_ACCOUNT: "me@example.com",
		MS_CLIENT_ID: "cid", MS_TENANT: "consumers", MS_CLIENT_SECRET: "x", SESSION_SECRET: "local-dev-secret-0123456789", GRAPH_BASE: MOCK + "/v1.0",
	};
}

async function signIn(env: Env, token: string, scopes: string | null, exp = 9_999_999_999_999) {
	await env.DB.prepare("INSERT INTO auth (id, account, refresh_enc, access_token, access_exp) VALUES (1, ?1, ?2, ?3, ?4)")
		.bind("me@example.com", await encrypt(env.SESSION_SECRET, "refresh-1"), token, exp).run();
	if (scopes) await env.DB.prepare("INSERT INTO settings (key, value) VALUES ('ms_scopes', ?1)").bind(scopes).run();
}

async function connect(env: Env) {
	const server = buildServer(env, { waitUntil() {}, passThroughOnException() {} } as unknown as ExecutionContext);
	const [a, b] = InMemoryTransport.createLinkedPair();
	await server.connect(a);
	const client = new Client({ name: "test", version: "1" });
	await client.connect(b);
	return client;
}
const call = async (c: Client, name: string, args: Record<string, unknown> = {}) => {
	const r = (await c.callTool({ name, arguments: args })) as { content: { text: string }[]; isError?: boolean };
	const text = r.content[0].text;
	let json: any = null;
	try { json = JSON.parse(text); } catch {}
	return { text, json, isError: !!r.isError };
};

let mock: ChildProcess;
beforeAll(async () => {
	mock = spawn(process.execPath, ["dev/mock-graph.mjs"], { stdio: "pipe" });
	await new Promise<void>((res) => mock.stdout!.on("data", () => res()));
});
afterAll(() => mock.kill());

describe("To Do tools", () => {
	let env: Env;
	let c: Client;
	beforeEach(async () => {
		env = makeEnv();
		await signIn(env, "fake", SCOPES);
		c = await connect(env);
	});

	it("lists tools: OneNote ones unchanged, To Do ones added", async () => {
		const names = (await c.listTools()).tools.map((t) => t.name);
		for (const n of ["list_notebooks", "read_page", "list_todos", "add_todo", "sync_now"]) expect(names).toContain(n);
		for (const n of ["todo_list_lists", "todo_list_tasks", "todo_create_task", "todo_update_task", "todo_delete_task"]) expect(names).toContain(n);
	});

	it("an OneNote tool still works", async () => {
		const r = await call(c, "list_notebooks");
		expect(r.json[0].name).toBe("My Notebook");
	});

	it("lists lists and open tasks in the default list", async () => {
		const lists = await call(c, "todo_list_lists");
		expect(lists.json.map((l: any) => l.name)).toEqual(["Tasks", "Flagged email", "Groceries"]);
		expect(lists.json[0].default).toBe(true);
		expect(lists.json[1].kind).toBe("flaggedEmails");
		const open = await call(c, "todo_list_tasks");
		expect(open.json.list_id).toBe("L1");
		expect(open.json.tasks.map((t: any) => t.title)).toEqual(["Renew registration"]);
		const t = open.json.tasks[0];
		expect(t.due).toBe("2026-12-15");
		expect(t.reminder).toBe("2026-12-14 09:00 ET");
		expect(t.important).toBe(true);
		expect(t.notes).toBe("DMV site");
		const all = await call(c, "todo_list_tasks", { show: "all" });
		expect(all.json.count).toBe(2);
		const done = await call(c, "todo_list_tasks", { show: "completed" });
		expect(done.json.tasks[0].done).toBe(true);
		const groceries = await call(c, "todo_list_tasks", { list_id: "L3" });
		expect(groceries.json.tasks[0].title).toBe("Milk");
	});

	it("creates, completes, edits, clears and deletes a task", async () => {
		const made = await call(c, "todo_create_task", { title: "Call the vet", due_date: "2026-12-18", notes: "Pepsi's shots", important: true, reminder: "2026-12-17T09:30" });
		expect(made.isError).toBe(false);
		const id = made.json.task.id;
		expect(made.json.task.due).toBe("2026-12-18");
		const state = await (await fetch(MOCK + "/_state")).json();
		const sent = state.todo.calls.at(-1).body;
		expect(sent.dueDateTime).toEqual({ dateTime: "2026-12-18T00:00:00", timeZone: "UTC" });
		expect(sent.reminderDateTime).toEqual({ dateTime: "2026-12-17T09:30:00", timeZone: "Eastern Standard Time" });
		expect(sent.isReminderOn).toBe(true);
		expect(sent.importance).toBe("high");
		expect(sent.body).toEqual({ content: "Pepsi's shots", contentType: "text" });

		const doneR = await call(c, "todo_update_task", { task_id: id, done: true });
		expect(doneR.json.task.done).toBe(true);
		expect((await call(c, "todo_list_tasks")).json.tasks.map((t: any) => t.id)).not.toContain(id);

		const edit = await call(c, "todo_update_task", { task_id: id, done: false, title: "Call the vet Monday", due_date: "", reminder: "" });
		expect(edit.json.task.title).toBe("Call the vet Monday");
		expect(edit.json.task.due).toBeUndefined();
		const sent2 = (await (await fetch(MOCK + "/_state")).json()).todo.calls.at(-1).body;
		expect(sent2).toEqual({ title: "Call the vet Monday", dueDateTime: null, isReminderOn: false, status: "notStarted" });

		expect((await call(c, "todo_update_task", { task_id: id })).isError).toBe(true);
		expect((await call(c, "todo_delete_task", { task_id: id })).text).toBe("Deleted.");
		const gone = await call(c, "todo_update_task", { task_id: id, done: true });
		expect(gone.isError).toBe(true);
		expect(gone.text).toMatch(/not found/);
	});

	it("rejects a bad date instead of sending it", async () => {
		const r = await call(c, "todo_create_task", { title: "x", due_date: "Dec 18" });
		expect(r.isError).toBe(true);
	});

	it("says to sign in again when the sign-in lacks To Do access", async () => {
		const env2 = makeEnv();
		await signIn(env2, "fake-notasks", BASE_SCOPES);
		const c2 = await connect(env2);
		for (const name of ["todo_list_lists", "todo_list_tasks"]) {
			const r = await call(c2, name);
			expect(r.isError).toBe(true);
			expect(r.text).toContain("https://app.example/auth/login");
		}
		// OneNote keeps working on that same sign-in
		expect((await call(c2, "list_notebooks")).json[0].name).toBe("My Notebook");
	});
});

describe("token refresh scopes", () => {
	let asked: string[];
	let refuseTasks: boolean;
	const realFetch = globalThis.fetch;
	beforeEach(() => {
		asked = [];
		refuseTasks = false;
		vi.stubGlobal("fetch", async (input: RequestInfo | URL, init?: RequestInit) => {
			const url = String(input instanceof Request ? input.url : input);
			if (url.startsWith("https://login.microsoftonline.com/")) {
				const scope = new URLSearchParams(String(init?.body)).get("scope")!;
				asked.push(scope);
				if (refuseTasks && scope.includes("Tasks.ReadWrite"))
					return new Response(JSON.stringify({ error: "invalid_grant", error_description: "AADSTS65001: consent required" }), { status: 400 });
				const granted = scope.split(" ").filter((s) => s !== "offline_access").map((s) => "https://graph.microsoft.com/" + s).join(" ");
				return new Response(JSON.stringify({ access_token: "new", refresh_token: "refresh-2", expires_in: 3600, scope: granted }));
			}
			return realFetch(input as any, init);
		});
	});
	afterEach(() => vi.unstubAllGlobals());

	it("an old sign-in (from before To Do) refreshes with only the old scopes, so OneNote sync keeps working", async () => {
		const env = makeEnv();
		await signIn(env, "old", null, 1);
		const r = await graph(env, "/me/onenote/notebooks");
		expect(r.ok).toBe(true);
		expect(asked).toEqual([BASE_SCOPES]);
		expect(await hasTasksScope(env)).toBe(false);
	});

	it("after signing in with To Do, refreshes keep asking for it", async () => {
		const env = makeEnv();
		await signIn(env, "old", null, 1);
		await saveTokens(env, "me@example.com", { access_token: "a", refresh_token: "r", expires_in: 0, scope: "https://graph.microsoft.com/Notes.ReadWrite https://graph.microsoft.com/Tasks.ReadWrite https://graph.microsoft.com/User.Read" });
		expect(await hasTasksScope(env)).toBe(true);
		await graph(env, "/me/onenote/notebooks");
		expect(asked).toEqual([SCOPES]);
		expect(await hasTasksScope(env)).toBe(true);
	});

	it("if To Do access is taken back, the refresh falls back and OneNote keeps working", async () => {
		const env = makeEnv();
		await signIn(env, "old", SCOPES, 1);
		refuseTasks = true;
		const r = await graph(env, "/me/onenote/notebooks");
		expect(r.ok).toBe(true);
		expect(asked).toEqual([SCOPES, BASE_SCOPES]);
		expect(await hasTasksScope(env)).toBe(false);
	});
});

describe("planner Outlook contacts (read-only, opt-in)", () => {
	const WITH = `${SCOPES} ${CONTACTS_SCOPE}`;
	it("a normal sign-in never asks for contacts, until they were approved once", async () => {
		const env = makeEnv();
		await signIn(env, "fake", SCOPES);
		expect(await signInScopes(env, false)).toBe(SCOPES);
		expect(await signInScopes(env, true)).toBe(WITH);
		await saveTokens(env, "me@example.com", { access_token: "a", refresh_token: "r", expires_in: 3600, scope: WITH });
		expect(await signInScopes(env, false)).toBe(WITH);
	});

	it("without approval: says so, gives the approval link, reads nothing", async () => {
		const { contactsStatus, listContacts } = await import("../src/contacts");
		const env = makeEnv();
		await signIn(env, "fake", SCOPES);
		expect(await contactsStatus(env)).toEqual({ granted: false, connect_url: "https://app.example/auth/login?contacts=1" });
		expect(await listContacts(env)).toEqual({ granted: false, contacts: [] });
	});

	it("with approval: every page and folder, one email and phone each, unnamed ones left out", async () => {
		const { contactsStatus, listContacts } = await import("../src/contacts");
		const env = makeEnv();
		await signIn(env, "fake", WITH);
		expect((await contactsStatus(env)).granted).toBe(true);
		expect((await listContacts(env)).contacts).toEqual([
			{ name: "Ann Lee", email: "ann@example.com", phone: "555-0101", company: "Acme", title: "Pilot" },
			{ name: "Bo Diaz", email: "bo@example.com", phone: "555-0102", company: "", title: "" },
			{ name: "Cy Ode", email: "", phone: "555-0103", company: "", title: "" },
			{ name: "Dee Fox", email: "", phone: "", company: "", title: "" },
		]);
		const env2 = makeEnv();
		await signIn(env2, "fake-nocontacts", WITH);
		expect(await listContacts(env2)).toEqual({ granted: false, contacts: [] });
	});

	it("a passing Microsoft outage doesn't lose any access", async () => {
		const env = makeEnv();
		await signIn(env, "old", WITH, 1);
		let calls = 0;
		vi.stubGlobal("fetch", async () => { calls++; return new Response(JSON.stringify({ error: "temporarily_unavailable" }), { status: 503 }); });
		try { await expect(graph(env, "/me/onenote/notebooks")).rejects.toThrow(/temporarily_unavailable/); } finally { vi.unstubAllGlobals(); }
		expect(calls).toBe(1);
		expect(await hasContactsScope(env)).toBe(true);
	});

	it.each([
		["contacts", CONTACTS_SCOPE, [WITH, SCOPES], true, false],
		["To Do", "Tasks.ReadWrite", [WITH, SCOPES, `${BASE_SCOPES} ${CONTACTS_SCOPE}`], false, true],
	])("if %s access is taken back, everything else keeps working", async (_what, refused, tried, tasks, contacts) => {
		const env = makeEnv();
		await signIn(env, "old", WITH, 1);
		const asked: string[] = [];
		const realFetch = globalThis.fetch;
		vi.stubGlobal("fetch", async (input: RequestInfo | URL, init?: RequestInit) => {
			if (!String(input).startsWith("https://login.microsoftonline.com/")) return realFetch(input as any, init);
			const scope = new URLSearchParams(String(init?.body)).get("scope")!;
			asked.push(scope);
			if (scope.includes(refused)) return new Response(JSON.stringify({ error: "invalid_grant" }), { status: 400 });
			return new Response(JSON.stringify({ access_token: "new", refresh_token: "r2", expires_in: 3600, scope }));
		});
		try { expect((await graph(env, "/me/onenote/notebooks")).ok).toBe(true); } finally { vi.unstubAllGlobals(); }
		expect(asked).toEqual(tried);
		expect(await hasTasksScope(env)).toBe(tasks);
		expect(await hasContactsScope(env)).toBe(contacts);
	});
});

describe("planner To Do access (PlannerTodo entrypoint helpers)", () => {
	let env: Env;
	beforeEach(async () => {
		env = makeEnv();
		await signIn(env, "fake", SCOPES);
	});

	it("finds or makes the named list", async () => {
		const { ensureList } = await import("../src/planner");
		const id = await ensureList(env, "Planner");
		expect(await ensureList(env, "planner")).toBe(id);
		expect(await ensureList(env, "Tasks")).toBe("L1");
	});

	it("creates, reads back, updates and deletes a task", async () => {
		const p = await import("../src/planner");
		const list = await p.ensureList(env, "Planner");
		const t = await p.createTask(env, list, { title: "Ship it", due: "2026-12-24", important: true, notes: "AgentHub 2.0", link: { url: "https://planner.example/#/tasks?t=1", name: "Open" } });
		expect(t).toMatchObject({ title: "Ship it", done: false, important: true, due: "2026-12-24", notes: "AgentHub 2.0" });
		const posted = (await (await fetch(MOCK + "/_state")).json()).todo.calls.filter((x: any) => x.method === "POST").at(-1);
		expect(posted.body.linkedResources[0]).toMatchObject({ webUrl: "https://planner.example/#/tasks?t=1", applicationName: "Projects planner" });
		expect((await p.listTasks(env, list)).map((x) => x.id)).toContain(t.id);
		const u = await p.updateTask(env, list, t.id, { done: true, due: null });
		expect(u).toMatchObject({ done: true, due: null });
		expect(await p.deleteTask(env, list, t.id)).toBe(true);
		expect(await p.deleteTask(env, list, t.id)).toBe(false);
		expect(await p.updateTask(env, list, t.id, { done: false })).toBeNull();
	});

	it("rejects a bad due date", async () => {
		const p = await import("../src/planner");
		const list = await p.ensureList(env, "Planner");
		await expect(p.createTask(env, list, { title: "x", due: "Dec 24" })).rejects.toThrow(/YYYY-MM-DD/);
	});
});
