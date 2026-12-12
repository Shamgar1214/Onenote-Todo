/**
 * MCP server at /mcp: lets an AI assistant (Claude, etc.) read and edit your OneNote and your to-dos,
 * through this app's own Microsoft sign-in. Each client is approved by you once on /authorize (see oauth.ts).
 *
 * Stateless Streamable HTTP: a fresh server per request, JSON responses, no sessions.
 */
import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { WebStandardStreamableHTTPServerTransport } from "@modelcontextprotocol/sdk/server/webStandardStreamableHttp.js";
import * as z from "zod";
import { getSetting, itemsForPage } from "./db";
import type { Env } from "./env";
import { graph, NotSignedIn, Throttled } from "./graph";
import { addItem, changeItem } from "./todos";
import { runSync } from "./sync";
import { registerTodoTools } from "./mstodo";

const MAX_HTML = 150_000;
const enc = encodeURIComponent;

type ToolResult = { content: { type: "text"; text: string }[]; isError?: boolean };
const ok = (v: unknown): ToolResult => ({ content: [{ type: "text", text: typeof v === "string" ? v : JSON.stringify(v, null, 2) }] });
const fail = (msg: string): ToolResult => ({ content: [{ type: "text", text: msg }], isError: true });

/** Turn errors into tool errors the model can read, instead of protocol errors. */
function tool<A>(fn: (args: A) => Promise<ToolResult>) {
	return async (args: A): Promise<ToolResult> => {
		try {
			return await fn(args);
		} catch (e) {
			if (e instanceof NotSignedIn) return fail("The app isn't signed in to Microsoft. Open the app and sign in again.");
			if (e instanceof Throttled) return fail(e.message);
			return fail((e as Error).message);
		}
	};
}

async function getJson<T>(env: Env, path: string, what: string): Promise<T> {
	const r = await graph(env, path);
	if (!r.ok) throw new Error(`${what} failed: ${r.status} ${(await r.text()).slice(0, 400)}`);
	return (await r.json()) as T;
}

async function getAll<T>(env: Env, path: string, what: string, cap = 500): Promise<T[]> {
	const out: T[] = [];
	let url: string | undefined = path;
	while (url && out.length < cap) {
		const j: { value: T[]; "@odata.nextLink"?: string } = await getJson(env, url, what);
		out.push(...j.value);
		url = j["@odata.nextLink"];
	}
	return out;
}

/** One PATCH on a page. OneNote answers 204 with no body. */
async function patch(env: Env, pageId: string, commands: object[]): Promise<void> {
	const r = await graph(env, `/me/onenote/pages/${enc(pageId)}/content`, {
		method: "PATCH",
		headers: { "Content-Type": "application/json" },
		body: JSON.stringify(commands),
	});
	if (!r.ok) throw new Error(`OneNote refused the change: ${r.status} ${(await r.text()).slice(0, 600)}`);
}

const pageId = z.string().min(1).describe("OneNote page id, from list_pages or find_pages");
const elementId = z
	.string()
	.min(1)
	.describe('Generated id of an element, from read_page (looks like "p:{...}{n}"). Ids change after every edit, so read the page again first.');
const html = z.string().min(1).max(200_000);

export function buildServer(env: Env, ctx: ExecutionContext): McpServer {
	const server = new McpServer(
		{
			name: "onenote-todo",
			title: "OneNote To-do",
			version: "1.2.0",
			websiteUrl: env.PUBLIC_URL,
			// MCP's serverInfo.icons. Clients that show server icons use these; some (Claude, as of late 2026) still show a generic one.
			icons: [
				{ src: `${env.PUBLIC_URL}/icon.svg`, mimeType: "image/svg+xml", sizes: ["any"] },
				{ src: `${env.PUBLIC_URL}/icon-192.png`, mimeType: "image/png", sizes: ["192x192"] },
				{ src: `${env.PUBLIC_URL}/icon-512.png`, mimeType: "image/png", sizes: ["512x512"] },
			],
		},
		{
			instructions:
				"The owner's OneNote (personal Microsoft account) and this to-do app. Find pages with list_notebooks → list_sections → list_pages, or find_pages. " +
				"Before any edit, call read_page to get current element ids: OneNote changes ids after every edit. " +
				"Edits are permanent in OneNote; there's no undo from here, so don't change or delete content the user didn't ask about. " +
				"Microsoft To Do (a separate app from the OneNote to-dos above) is reached with the todo_* tools: todo_list_lists, then todo_list_tasks.",
		},
	);

	server.registerTool(
		"list_notebooks",
		{ title: "List notebooks", description: "List your OneNote notebooks.", annotations: { readOnlyHint: true } },
		tool(async () => {
			const nbs = await getAll<{ id: string; displayName: string; lastModifiedDateTime: string }>(
				env, "/me/onenote/notebooks?$select=id,displayName,lastModifiedDateTime&$orderby=displayName", "Listing notebooks");
			return ok(nbs.map((n) => ({ id: n.id, name: n.displayName, modified: n.lastModifiedDateTime })));
		}),
	);

	server.registerTool(
		"list_sections",
		{
			title: "List sections",
			description: "List OneNote sections, in one notebook or in all of them.",
			inputSchema: { notebook_id: z.string().optional().describe("Notebook id from list_notebooks; leave out for every notebook") },
			annotations: { readOnlyHint: true },
		},
		tool(async ({ notebook_id }) => {
			const path = notebook_id
				? `/me/onenote/notebooks/${enc(notebook_id)}/sections?$select=id,displayName&$expand=parentNotebook($select=displayName)`
				: "/me/onenote/sections?$select=id,displayName&$expand=parentNotebook($select=displayName)&$top=100";
			const s = await getAll<{ id: string; displayName: string; parentNotebook?: { displayName: string } }>(env, path, "Listing sections");
			return ok(s.map((x) => ({ id: x.id, name: x.displayName, notebook: x.parentNotebook?.displayName ?? "" })));
		}),
	);

	type PageRow = { id: string; title: string; lastModifiedDateTime: string; createdDateTime?: string; links?: { oneNoteWebUrl?: { href: string } }; parentSection?: { displayName: string } };
	const pageOut = (p: PageRow) => ({ id: p.id, title: p.title, section: p.parentSection?.displayName, modified: p.lastModifiedDateTime, created: p.createdDateTime, url: p.links?.oneNoteWebUrl?.href });

	server.registerTool(
		"list_pages",
		{
			title: "List pages",
			description: "List the pages of a section, newest-changed first. Blank titles show as an empty string.",
			inputSchema: {
				section_id: z.string().min(1).describe("Section id from list_sections"),
				top: z.number().int().min(1).max(500).optional().describe("How many pages (default 100)"),
			},
			annotations: { readOnlyHint: true },
		},
		tool(async ({ section_id, top }) => {
			const n = top ?? 100;
			const pages = await getAll<PageRow>(
				env,
				`/me/onenote/sections/${enc(section_id)}/pages?$select=id,title,lastModifiedDateTime,createdDateTime,links&$orderby=lastModifiedDateTime desc&$top=${Math.min(n, 100)}`,
				"Listing pages", n);
			return ok(pages.slice(0, n).map(pageOut));
		}),
	);

	server.registerTool(
		"find_pages",
		{
			title: "Find pages by title",
			description: "Find pages whose title contains some text, across all notebooks (or one section).",
			inputSchema: {
				title_contains: z.string().min(1),
				section_id: z.string().optional(),
			},
			annotations: { readOnlyHint: true },
		},
		tool(async ({ title_contains, section_id }) => {
			const q = title_contains.toLowerCase().replace(/'/g, "''");
			const base = section_id ? `/me/onenote/sections/${enc(section_id)}/pages` : "/me/onenote/pages";
			const pages = await getAll<PageRow>(
				env,
				`${base}?$filter=${enc(`contains(tolower(title),'${q}')`)}&$select=id,title,lastModifiedDateTime,links&$expand=parentSection($select=displayName)&$top=100`,
				"Finding pages", 200);
			return ok(pages.map(pageOut));
		}),
	);

	server.registerTool(
		"read_page",
		{
			title: "Read page",
			description:
				"Read a page's HTML with OneNote's generated element ids (id=\"p:{...}{n}\"), which the edit tools target. " +
				"The page's title is in <title>. Ids change after every edit.",
			inputSchema: { page_id: pageId },
			annotations: { readOnlyHint: true },
		},
		tool(async ({ page_id }) => {
			const r = await graph(env, `/me/onenote/pages/${enc(page_id)}/content?includeIDs=true`);
			if (r.status === 404) return fail("No such page (it may have been deleted or moved).");
			if (!r.ok) throw new Error(`Reading page failed: ${r.status} ${(await r.text()).slice(0, 400)}`);
			let text = await r.text();
			if (text.length > MAX_HTML) text = text.slice(0, MAX_HTML) + `\n<!-- cut: page is ${text.length} characters; only the first ${MAX_HTML} are shown -->`;
			return ok(text);
		}),
	);

	server.registerTool(
		"rename_page",
		{
			title: "Rename page",
			description: "Set a page's title.",
			inputSchema: { page_id: pageId, title: z.string().min(1).max(500) },
			annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: true },
		},
		tool(async ({ page_id, title }) => {
			const safe = title.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
			await patch(env, page_id, [{ target: "title", action: "replace", content: safe }]);
			return ok(`Title set to "${title}".`);
		}),
	);

	server.registerTool(
		"replace_element",
		{
			title: "Replace element",
			description:
				"Replace one element on a page (p, li, h1-h6, ul/ol, table, div within a div, img) with new HTML. " +
				"Use the generated id from read_page. To change a to-do, keep data-tag=\"to-do\" (or \"to-do:completed\") on the new element.",
			inputSchema: { page_id: pageId, element_id: elementId, html: html.describe("Well-formed HTML that takes the element's place") },
			annotations: { readOnlyHint: false, destructiveHint: true },
		},
		tool(async ({ page_id, element_id, html }) => {
			await patch(env, page_id, [{ target: element_id, action: "replace", content: html }]);
			return ok("Replaced. Element ids on this page have changed; read the page again before another edit.");
		}),
	);

	server.registerTool(
		"delete_element",
		{
			title: "Delete element",
			description:
				"Blank out one element on a page, by its generated id from read_page. OneNote's API has no delete and refuses an empty replacement " +
				"(error 20121), so this replaces the element with an empty paragraph, which leaves a blank line where it was.",
			inputSchema: { page_id: pageId, element_id: elementId },
			annotations: { readOnlyHint: false, destructiveHint: true },
		},
		tool(async ({ page_id, element_id }) => {
			// content "" is refused by OneNote (400, code 20121, "$content: is invalid"); an empty <p> is accepted.
			await patch(env, page_id, [{ target: element_id, action: "replace", content: "<p></p>" }]);
			return ok("Removed (an empty line is left in its place). Read the page again to check, and before another edit.");
		}),
	);

	server.registerTool(
		"add_to_page",
		{
			title: "Add to page",
			description:
				"Add HTML to a page: at the end (default) or start of the page, or just before/after an element. " +
				"For a to-do use <p data-tag=\"to-do\">text</p>.",
			inputSchema: {
				page_id: pageId,
				html: html.describe("Well-formed HTML to add"),
				element_id: elementId.optional().describe("Put it next to this element instead of at the end of the page"),
				position: z.enum(["after", "before"]).optional().describe("With element_id: after (default) or before it. Without: after = end of page, before = start"),
			},
			annotations: { readOnlyHint: false, destructiveHint: false },
		},
		tool(async ({ page_id, html, element_id, position }) => {
			const cmd = element_id
				? { target: element_id, action: "insert", position: position ?? "after", content: html }
				: { target: "body", action: "append", position: position ?? "after", content: html };
			await patch(env, page_id, [cmd]);
			return ok("Added.");
		}),
	);

	server.registerTool(
		"create_page",
		{
			title: "Create page",
			description: "Make a new page in a section.",
			inputSchema: {
				section_id: z.string().min(1),
				title: z.string().min(1).max(500),
				html: z.string().max(200_000).optional().describe("Body HTML (no <html>/<head>; just the content)"),
			},
			annotations: { readOnlyHint: false, destructiveHint: false },
		},
		tool(async ({ section_id, title, html }) => {
			const esc = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
			const doc = `<!DOCTYPE html><html><head><title>${esc(title)}</title><meta name="created" content="${new Date().toISOString()}" /></head><body>${html ?? ""}</body></html>`;
			const r = await graph(env, `/me/onenote/sections/${enc(section_id)}/pages`, { method: "POST", headers: { "Content-Type": "application/xhtml+xml" }, body: doc });
			if (!r.ok) throw new Error(`Creating the page failed: ${r.status} ${(await r.text()).slice(0, 400)}`);
			const p = (await r.json()) as PageRow;
			return ok({ id: p.id, title: p.title, url: p.links?.oneNoteWebUrl?.href });
		}),
	);

	// ---------- the to-do app ----------

	server.registerTool(
		"list_todos",
		{
			title: "List to-dos",
			description:
				"To-dos from the app's tracked OneNote sections, grouped by page. Only sections ticked in the app's Settings are tracked. " +
				"Use the ids with set_todo and add_todo.",
			inputSchema: {
				include_done: z.boolean().optional().describe("Include finished to-dos (default false)"),
				page_id: z.string().optional().describe("Only this page"),
			},
			annotations: { readOnlyHint: true },
		},
		tool(async ({ include_done, page_id }) => {
			const { results: pages } = await env.DB.prepare(
				`SELECT p.page_id, p.title, s.name AS section, s.notebook FROM pages p JOIN sections s ON s.id = p.section_id
				 WHERE s.tracked = 1 AND p.gone = 0 AND p.has_todos = 1 ${page_id ? "AND p.page_id = ?1" : ""} ORDER BY s.notebook, s.name, p.modified DESC`,
			).bind(...(page_id ? [page_id] : [])).all<{ page_id: string; title: string; section: string; notebook: string }>();
			const out = [];
			for (const p of pages) {
				const items = (await itemsForPage(env, p.page_id)).filter((i) => include_done || !i.done);
				if (!items.length && !page_id) continue;
				out.push({
					page_id: p.page_id, page: p.title, section: `${p.notebook} / ${p.section}`,
					todos: items.map((i) => ({ id: i.id, text: i.text, done: i.done, heading: i.heading || undefined, unsent: i.dirtyDone || i.dirtyText || i.pendingCreate || undefined })),
				});
			}
			if (!out.length) {
				const tracked = await env.DB.prepare("SELECT COUNT(*) AS n FROM sections WHERE tracked = 1").first<{ n: number }>();
				if (!tracked?.n) return ok("No sections are tracked yet. Tick sections in the app's Settings first.");
			}
			return ok({ last_sync: await getSetting(env, "last_sync"), groups: out });
		}),
	);

	server.registerTool(
		"set_todo",
		{
			title: "Check off or edit a to-do",
			description: "Tick or untick a to-do, or change its text. It's written to OneNote within seconds (or on the next sync).",
			inputSchema: {
				todo_id: z.string().min(1).describe("id from list_todos"),
				done: z.boolean().optional(),
				text: z.string().min(1).max(2000).optional(),
			},
			annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: true },
		},
		tool(async ({ todo_id, done, text }) => {
			if (done === undefined && text === undefined) return fail("Give done, text or both.");
			const it = await changeItem(env, ctx, todo_id, { done, text });
			if (!it) return fail("No such to-do. Call list_todos for current ids.");
			return ok({ id: it.id, text: it.text, done: it.done });
		}),
	);

	server.registerTool(
		"add_todo",
		{
			title: "Add a to-do",
			description: "Add a to-do to a page that's already a group in the app (from list_todos). It's written to OneNote within seconds.",
			inputSchema: {
				page_id: z.string().min(1).describe("page_id from list_todos"),
				text: z.string().min(1).max(2000),
				heading: z.string().optional().describe("Put it under this heading on the page (default: the last one)"),
			},
			annotations: { readOnlyHint: false, destructiveHint: false },
		},
		tool(async ({ page_id, text, heading }) => {
			const known = await env.DB.prepare("SELECT 1 FROM pages WHERE page_id = ? AND gone = 0").bind(page_id).first();
			if (!known) return fail("That page isn't a group in the app. Use add_to_page with <p data-tag=\"to-do\">…</p> for other pages.");
			const { item } = await addItem(env, ctx, { pageId: page_id, text, heading });
			return ok({ id: item.id, text: item.text });
		}),
	);

	server.registerTool(
		"sync_now",
		{ title: "Sync now", description: "Pull changes from OneNote into the app and push unsent ones.", annotations: { readOnlyHint: false, destructiveHint: false } },
		tool(async () => ok(await runSync(env))),
	);

	// ---------- Microsoft To Do ----------
	registerTodoTools(server, env, tool);

	return server;
}

export async function handleMcp(request: Request, env: Env, ctx: ExecutionContext): Promise<Response> {
	if (request.method !== "POST") {
		return new Response(JSON.stringify({ jsonrpc: "2.0", error: { code: -32000, message: "Method not allowed." }, id: null }), {
			status: 405, headers: { Allow: "POST", "Content-Type": "application/json" },
		});
	}
	const server = buildServer(env, ctx);
	const transport = new WebStandardStreamableHTTPServerTransport({ sessionIdGenerator: undefined, enableJsonResponse: true });
	await server.connect(transport);
	return transport.handleRequest(request);
}
