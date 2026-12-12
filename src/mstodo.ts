/**
 * Microsoft To Do tools for the MCP server, through the same Microsoft sign-in (needs Tasks.ReadWrite).
 * Graph docs: /me/todo/lists, /me/todo/lists/{id}/tasks.
 */
import type { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import * as z from "zod";
import type { Env } from "./env";
import { graph, NeedsTasksConsent } from "./graph";

type ToolResult = { content: { type: "text"; text: string }[]; isError?: boolean };
type Wrap = <A>(fn: (args: A) => Promise<ToolResult>) => (args: A) => Promise<ToolResult>;
const ok = (v: unknown): ToolResult => ({ content: [{ type: "text", text: typeof v === "string" ? v : JSON.stringify(v, null, 2) }] });
const fail = (msg: string): ToolResult => ({ content: [{ type: "text", text: msg }], isError: true });
const enc = encodeURIComponent;

/** Owner's time zone, for reminders (Windows name, which Graph accepts everywhere). */
const TZ_WINDOWS = "Eastern Standard Time";
const TZ_IANA = "America/New_York";

interface DT { dateTime: string; timeZone: string }
interface TodoList { id: string; displayName: string; isOwner?: boolean; isShared?: boolean; wellknownListName?: string }
interface TodoTask {
	id: string; title: string; status: string; importance: string;
	createdDateTime?: string; lastModifiedDateTime?: string; completedDateTime?: DT;
	dueDateTime?: DT; reminderDateTime?: DT; isReminderOn?: boolean;
	body?: { content: string; contentType: string };
	recurrence?: unknown;
}

/** One To Do call. 401/403 means the sign-in lacks To Do access. */
async function todo(env: Env, path: string, init: RequestInit = {}, what = "Microsoft To Do"): Promise<Response> {
	const r = await graph(env, "/me/todo" + path, init);
	if (r.status === 401 || r.status === 403) throw new NeedsTasksConsent(env);
	if (r.status === 404) throw new Error(`${what}: not found (the list or task may have been deleted; list them again for current ids).`);
	if (!r.ok) throw new Error(`${what} failed: ${r.status} ${(await r.text()).slice(0, 400)}`);
	return r;
}

async function getAll<T>(env: Env, path: string, what: string, cap: number): Promise<T[]> {
	const out: T[] = [];
	let url: string | undefined = path;
	while (url && out.length < cap) {
		const r = url.startsWith("http") ? await graph(env, url) : await todo(env, url, {}, what);
		if (r.status === 401 || r.status === 403) throw new NeedsTasksConsent(env);
		if (!r.ok) throw new Error(`${what} failed: ${r.status} ${(await r.text()).slice(0, 400)}`);
		const j = (await r.json()) as { value: T[]; "@odata.nextLink"?: string };
		out.push(...j.value);
		url = j["@odata.nextLink"];
	}
	return out.slice(0, cap);
}

async function defaultListId(env: Env): Promise<string> {
	const lists = await getAll<TodoList>(env, "/lists", "Listing To Do lists", 200);
	const d = lists.find((l) => l.wellknownListName === "defaultList") ?? lists[0];
	if (!d) throw new Error("No To Do lists found.");
	return d.id;
}

/** To Do keeps a due date as a day. Graph stores the day you send at midnight of the given zone, and To Do shows the date part,
 * so a day is sent as midnight UTC (sending it in Eastern time can show a day early elsewhere). */
const dueOut = (d: string): DT => ({ dateTime: `${d}T00:00:00`, timeZone: "UTC" });
const dueIn = (d?: DT) => (d?.dateTime ? d.dateTime.slice(0, 10) : undefined);

/** Graph returns reminders in UTC; show them in Eastern time. */
function localTime(d?: DT): string | undefined {
	if (!d?.dateTime) return undefined;
	const utc = d.timeZone?.toUpperCase() === "UTC" ? new Date(d.dateTime.replace(/Z?$/, "Z")) : null;
	if (!utc || isNaN(+utc)) return `${d.dateTime} (${d.timeZone})`;
	const p = Object.fromEntries(new Intl.DateTimeFormat("en-CA", {
		timeZone: TZ_IANA, year: "numeric", month: "2-digit", day: "2-digit", hour: "2-digit", minute: "2-digit", hourCycle: "h23",
	}).formatToParts(utc).map((x) => [x.type, x.value]));
	return `${p.year}-${p.month}-${p.day} ${p.hour}:${p.minute} ET`;
}

function taskOut(t: TodoTask) {
	const notes = t.body?.content?.trim();
	return {
		id: t.id,
		title: t.title,
		done: t.status === "completed",
		status: t.status === "completed" || t.status === "notStarted" ? undefined : t.status,
		important: t.importance === "high" || undefined,
		due: dueIn(t.dueDateTime),
		reminder: t.isReminderOn ? localTime(t.reminderDateTime) : undefined,
		repeats: t.recurrence ? true : undefined,
		notes: notes ? (notes.length > 2000 ? notes.slice(0, 2000) + "…" : notes) : undefined,
		created: t.createdDateTime,
		completed: t.status === "completed" ? localTime(t.completedDateTime) : undefined,
	};
}

const date = z.string().regex(/^\d{4}-\d{2}-\d{2}$/, "Use YYYY-MM-DD");
const localDateTime = z
	.string()
	.regex(/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}(:\d{2})?$/, "Use YYYY-MM-DDTHH:MM, in Eastern time")
	.describe("Reminder time, Eastern time, as YYYY-MM-DDTHH:MM");
const listId = z.string().min(1).describe("List id from todo_list_lists; leave out for the default Tasks list");
const taskId = z.string().min(1).describe("Task id from todo_list_tasks");

function taskBody(a: { title?: string; notes?: string; due_date?: string | null; important?: boolean; reminder?: string | null; done?: boolean }) {
	const b: Record<string, unknown> = {};
	if (a.title !== undefined) b.title = a.title;
	if (a.notes !== undefined) b.body = { content: a.notes, contentType: "text" };
	if (a.due_date !== undefined) b.dueDateTime = a.due_date === null ? null : dueOut(a.due_date);
	if (a.important !== undefined) b.importance = a.important ? "high" : "normal";
	if (a.reminder !== undefined) {
		if (a.reminder === null) b.isReminderOn = false;
		else {
			b.isReminderOn = true;
			b.reminderDateTime = { dateTime: a.reminder.length === 16 ? a.reminder + ":00" : a.reminder, timeZone: TZ_WINDOWS };
		}
	}
	if (a.done !== undefined) b.status = a.done ? "completed" : "notStarted";
	return b;
}

export function registerTodoTools(server: McpServer, env: Env, tool: Wrap) {
	server.registerTool(
		"todo_list_lists",
		{ title: "List Microsoft To Do lists", description: "List your Microsoft To Do lists (Tasks, Flagged email, and your own lists).", annotations: { readOnlyHint: true } },
		tool(async () => {
			const lists = await getAll<TodoList>(env, "/lists", "Listing To Do lists", 200);
			return ok(lists.map((l) => ({
				id: l.id, name: l.displayName,
				default: l.wellknownListName === "defaultList" || undefined,
				kind: l.wellknownListName && l.wellknownListName !== "none" && l.wellknownListName !== "defaultList" ? l.wellknownListName : undefined,
				shared: l.isShared || undefined,
			})));
		}),
	);

	server.registerTool(
		"todo_list_tasks",
		{
			title: "List Microsoft To Do tasks",
			description: "List tasks in a Microsoft To Do list (default: the Tasks list). Open tasks only unless you ask for more. Due dates are days (YYYY-MM-DD); reminders are Eastern time.",
			inputSchema: {
				list_id: listId.optional(),
				show: z.enum(["open", "completed", "all"]).optional().describe("open (default), completed or all"),
				top: z.number().int().min(1).max(500).optional().describe("How many at most (default 100)"),
			},
			annotations: { readOnlyHint: true },
		},
		tool(async ({ list_id, show, top }) => {
			const id = list_id ?? (await defaultListId(env));
			const which = show ?? "open";
			const filter = which === "open" ? "status ne 'completed'" : which === "completed" ? "status eq 'completed'" : "";
			const q = new URLSearchParams({ $top: String(Math.min(top ?? 100, 100)) });
			if (filter) q.set("$filter", filter);
			const tasks = await getAll<TodoTask>(env, `/lists/${enc(id)}/tasks?${q}`, "Listing To Do tasks", top ?? 100);
			return ok({ list_id: id, count: tasks.length, tasks: tasks.map(taskOut) });
		}),
	);

	server.registerTool(
		"todo_create_task",
		{
			title: "Add a Microsoft To Do task",
			description: "Add a task to Microsoft To Do (default: the Tasks list).",
			inputSchema: {
				title: z.string().min(1).max(255),
				list_id: listId.optional(),
				due_date: date.optional().describe("Due day, YYYY-MM-DD"),
				notes: z.string().max(20_000).optional(),
				important: z.boolean().optional(),
				reminder: localDateTime.optional(),
			},
			annotations: { readOnlyHint: false, destructiveHint: false },
		},
		tool(async ({ title, list_id, due_date, notes, important, reminder }) => {
			const id = list_id ?? (await defaultListId(env));
			const r = await todo(env, `/lists/${enc(id)}/tasks`, {
				method: "POST",
				headers: { "Content-Type": "application/json" },
				body: JSON.stringify(taskBody({ title, notes, due_date, important, reminder })),
			}, "Adding the task");
			return ok({ list_id: id, task: taskOut((await r.json()) as TodoTask) });
		}),
	);

	server.registerTool(
		"todo_update_task",
		{
			title: "Update or complete a Microsoft To Do task",
			description: "Tick off, reopen or change a To Do task. Only the fields you give change. Pass an empty string for due_date or reminder to clear it.",
			inputSchema: {
				task_id: taskId,
				list_id: listId.optional(),
				done: z.boolean().optional(),
				title: z.string().min(1).max(255).optional(),
				due_date: z.union([date, z.literal("")]).optional().describe("Due day YYYY-MM-DD, or \"\" to clear"),
				notes: z.string().max(20_000).optional().describe("Replaces the task's notes"),
				important: z.boolean().optional(),
				reminder: z.union([localDateTime, z.literal("")]).optional().describe("Eastern time YYYY-MM-DDTHH:MM, or \"\" to turn off"),
			},
			annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: true },
		},
		tool(async ({ task_id, list_id, done, title, due_date, notes, important, reminder }) => {
			const body = taskBody({
				title, notes, important, done,
				due_date: due_date === "" ? null : due_date,
				reminder: reminder === "" ? null : reminder,
			});
			if (!Object.keys(body).length) return fail("Give at least one thing to change.");
			const id = list_id ?? (await defaultListId(env));
			const r = await todo(env, `/lists/${enc(id)}/tasks/${enc(task_id)}`, {
				method: "PATCH",
				headers: { "Content-Type": "application/json" },
				body: JSON.stringify(body),
			}, "Updating the task");
			return ok({ list_id: id, task: taskOut((await r.json()) as TodoTask) });
		}),
	);

	server.registerTool(
		"todo_delete_task",
		{
			title: "Delete a Microsoft To Do task",
			description: "Delete a To Do task for good. To finish a task, use todo_update_task with done=true instead.",
			inputSchema: { task_id: taskId, list_id: listId.optional() },
			annotations: { readOnlyHint: false, destructiveHint: true },
		},
		tool(async ({ task_id, list_id }) => {
			const id = list_id ?? (await defaultListId(env));
			await todo(env, `/lists/${enc(id)}/tasks/${enc(task_id)}`, { method: "DELETE" }, "Deleting the task");
			return ok("Deleted.");
		}),
	);
}
