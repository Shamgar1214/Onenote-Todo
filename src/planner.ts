/**
 * Microsoft To Do for Josiah's projects planner (projects-tracker Worker), through this Worker's Microsoft sign-in.
 * The planner reaches these through a service binding to the PlannerTodo entrypoint (src/planner-rpc.ts); nothing
 * here is reachable over HTTP. Approved by Josiah, Dec 20 2026: "Borrow the OneNote Todo sign-in".
 */
import type { Env } from "./env";
import { graph, NeedsTasksConsent } from "./graph";

const enc = encodeURIComponent;

/** A To Do task as the planner sees it. Due is a day (YYYY-MM-DD). */
export interface PlannerTodoTask {
	id: string;
	title: string;
	done: boolean;
	important: boolean;
	due: string | null;
	notes: string;
	modified: string | null;
}
/** Fields the planner may set. undefined leaves a field alone; null clears due. */
export interface PlannerTodoFields {
	title?: string;
	done?: boolean;
	important?: boolean;
	due?: string | null;
	notes?: string;
	/** Shown in To Do as a link back to the planner (create only). */
	link?: { url: string; name: string };
}

interface GraphTask {
	id: string; title: string; status: string; importance: string; lastModifiedDateTime?: string;
	dueDateTime?: { dateTime: string; timeZone: string }; body?: { content: string; contentType: string };
}

async function call(env: Env, path: string, init: RequestInit = {}): Promise<Response> {
	const r = await graph(env, "/me/todo" + path, init);
	if (r.status === 401 || r.status === 403) throw new NeedsTasksConsent(env);
	return r;
}
async function ok(r: Response, what: string): Promise<Response> {
	if (!r.ok) throw new Error(`${what} failed: ${r.status} ${(await r.text()).slice(0, 300)}`);
	return r;
}
const DAY = /^\d{4}-\d{2}-\d{2}$/;
function out(t: GraphTask): PlannerTodoTask {
	return {
		id: t.id, title: t.title, done: t.status === "completed", important: t.importance === "high",
		due: t.dueDateTime?.dateTime ? t.dueDateTime.dateTime.slice(0, 10) : null,
		notes: t.body?.content ?? "", modified: t.lastModifiedDateTime ?? null,
	};
}
function body(f: PlannerTodoFields, create: boolean): Record<string, unknown> {
	const b: Record<string, unknown> = {};
	if (f.title !== undefined) b.title = String(f.title).slice(0, 255);
	if (f.done !== undefined) b.status = f.done ? "completed" : "notStarted";
	if (f.important !== undefined) b.importance = f.important ? "high" : "normal";
	if (f.due !== undefined) {
		if (f.due !== null && !DAY.test(f.due)) throw new Error("due must be YYYY-MM-DD or null");
		// Same as the MCP tools: a day goes as midnight UTC so To Do shows that date everywhere.
		b.dueDateTime = f.due === null ? null : { dateTime: `${f.due}T00:00:00`, timeZone: "UTC" };
	}
	if (f.notes !== undefined) b.body = { content: String(f.notes).slice(0, 20_000), contentType: "text" };
	if (create && f.link?.url) {
		b.linkedResources = [{ webUrl: f.link.url, applicationName: "Projects planner", displayName: String(f.link.name || "Open in the planner").slice(0, 255) }];
	}
	return b;
}

/** The id of the list with this name, made if it doesn't exist yet. */
export async function ensureList(env: Env, name: string): Promise<string> {
	const want = String(name || "").trim();
	if (!want) throw new Error("list name is required");
	let url: string | undefined = "/lists";
	while (url) {
		const r = await ok(url.startsWith("http") ? await graph(env, url) : await call(env, url), "Listing To Do lists");
		const j = (await r.json()) as { value: { id: string; displayName: string }[]; "@odata.nextLink"?: string };
		const hit = j.value.find((l) => l.displayName.toLowerCase() === want.toLowerCase());
		if (hit) return hit.id;
		url = j["@odata.nextLink"];
	}
	const r = await ok(await call(env, "/lists", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ displayName: want }) }), "Making the To Do list");
	return ((await r.json()) as { id: string }).id;
}

/** Every task in a list (open and finished), up to 2000. */
export async function listTasks(env: Env, listId: string): Promise<PlannerTodoTask[]> {
	const out_: PlannerTodoTask[] = [];
	let url: string | undefined = `/lists/${enc(listId)}/tasks?$top=100`;
	while (url && out_.length < 2000) {
		const r = await ok(url.startsWith("http") ? await graph(env, url) : await call(env, url), "Listing To Do tasks");
		const j = (await r.json()) as { value: GraphTask[]; "@odata.nextLink"?: string };
		out_.push(...j.value.map(out));
		url = j["@odata.nextLink"];
	}
	return out_;
}

export async function createTask(env: Env, listId: string, f: PlannerTodoFields): Promise<PlannerTodoTask> {
	if (!String(f.title ?? "").trim()) throw new Error("title is required");
	const r = await ok(await call(env, `/lists/${enc(listId)}/tasks`, { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(body(f, true)) }), "Adding the To Do task");
	return out((await r.json()) as GraphTask);
}

/** null when the task is gone from To Do. */
export async function updateTask(env: Env, listId: string, id: string, f: PlannerTodoFields): Promise<PlannerTodoTask | null> {
	const b = body(f, false);
	const r = await call(env, `/lists/${enc(listId)}/tasks/${enc(id)}`, Object.keys(b).length ? { method: "PATCH", headers: { "Content-Type": "application/json" }, body: JSON.stringify(b) } : {});
	if (r.status === 404) return null;
	await ok(r, "Updating the To Do task");
	return out((await r.json()) as GraphTask);
}

/** true when deleted, false when it was already gone. */
export async function deleteTask(env: Env, listId: string, id: string): Promise<boolean> {
	const r = await call(env, `/lists/${enc(listId)}/tasks/${enc(id)}`, { method: "DELETE" });
	if (r.status === 404) return false;
	await ok(r, "Deleting the To Do task");
	return true;
}
