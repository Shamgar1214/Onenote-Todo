/**
 * OneNote Todo: a personal todo web app with two-way OneNote sync.
 * Routes: /auth/* (Microsoft sign-in), /api/* (the app's data), everything else is the app itself (public/).
 */
import { Hono, type Context } from "hono";
import { deleteCookie, getCookie, setCookie } from "hono/cookie";
import { pkceChallenge, randomToken, sign, verify } from "./crypto";
import { getSetting, itemsForPage, now } from "./db";
import { addItem, changeItem, type ItemChange, type NewItem } from "./todos";
import type { Env } from "./env";
import { handleMcp } from "./mcp";
import { decideConsent, OWNER, provider, showConsent, type OAuthEnv } from "./oauth";
import { authority, exchangeCode, hasContactsScope, listSections, me, NotSignedIn, saveTokens, signInScopes, Throttled } from "./graph";
import { loadInk, recognize, storeInk } from "./ink";
import type { Item } from "./merge";
import { backoffUntil, pullPage, runSync } from "./sync";

// Private To Do access for the projects planner (service binding only, no HTTP route).
export { PlannerTodo } from "./planner-rpc";

type C = Context<{ Bindings: OAuthEnv; Variables: { account: string } }>;
const app = new Hono<{ Bindings: OAuthEnv; Variables: { account: string } }>();

const SESSION_DAYS = 30;
const cookieOpts = { httpOnly: true, secure: true, sameSite: "Lax" as const, path: "/" };

// ---------- Microsoft sign-in ----------

app.get("/auth/login", async (c) => {
	const state = randomToken(16);
	const verifier = randomToken(48);
	// After sign-in, go back to an MCP connection request if that's what sent you here. Only /authorize is allowed.
	const nextRaw = c.req.query("next") ?? "";
	const next = nextRaw.startsWith("/auth/authorize?") && !nextRaw.includes("|") ? nextRaw : "";
	// ?contacts=1 (linked from the planner's Contacts page) also asks for read-only access to Outlook contacts.
	const contacts = c.req.query("contacts") === "1";
	const scope = await signInScopes(c.env, contacts);
	setCookie(c, "oauth", await sign(c.env.SESSION_SECRET, `${state}|${verifier}|${next}|${contacts ? "contacts" : ""}|${scope}`), { ...cookieOpts, maxAge: 600 });
	const u = new URL(authority(c.env) + "/authorize");
	u.search = new URLSearchParams({
		client_id: c.env.MS_CLIENT_ID,
		response_type: "code",
		redirect_uri: c.env.PUBLIC_URL + "/auth/callback",
		response_mode: "query",
		scope,
		state,
		code_challenge: await pkceChallenge(verifier),
		code_challenge_method: "S256",
	}).toString();
	return c.redirect(u.toString());
});

app.get("/auth/callback", async (c) => {
	const saved = await verify(c.env.SESSION_SECRET, getCookie(c, "oauth"));
	deleteCookie(c, "oauth", { path: "/" });
	const [state, verifier, next, contacts, scope] = saved?.split("|") ?? [];
	if (!state || state !== c.req.query("state")) return c.text("Sign-in expired. Go back and try again.", 400);
	const err = c.req.query("error");
	if (err) return c.text(`Microsoft said: ${c.req.query("error_description") ?? err}`, 400);
	const tokens = await exchangeCode(c.env, c.req.query("code") ?? "", verifier, scope || undefined);
	const who = await me(c.env, tokens.access_token);
	const account = (who.userPrincipalName || who.mail || "").toLowerCase();
	const allowed = (c.env.ALLOWED_ACCOUNT || "").toLowerCase().trim();
	if (!allowed || account !== allowed) {
		return c.text(`You signed in as ${account || "an account with no address"}, which isn't the one this app is set up for (ALLOWED_ACCOUNT).`, 403);
	}
	await saveTokens(c.env, account, tokens);
	const exp = Date.now() + SESSION_DAYS * 86_400_000;
	setCookie(c, "session", await sign(c.env.SESSION_SECRET, `${account}|${exp}`), { ...cookieOpts, maxAge: SESSION_DAYS * 86_400 });
	if (contacts) return c.text((await hasContactsScope(c.env)) ? "Done. The planner can now read your Outlook contacts, and can't change them. Close this tab and go back to it." : "Microsoft signed you in but didn't give access to contacts. Go back to the planner and try again.");
	return c.redirect(next && next.startsWith("/auth/authorize?") ? next : "/");
});

app.post("/auth/logout", (c) => {
	deleteCookie(c, "session", { path: "/" });
	return c.json({ ok: true });
});

// ---------- API (signed-in only) ----------

/** The signed-in account from the session cookie, or null. */
async function sessionAccount(c: C): Promise<string | null> {
	const v = await verify(c.env.SESSION_SECRET, getCookie(c, "session"));
	const [account, exp] = v?.split("|") ?? [];
	const allowed = (c.env.ALLOWED_ACCOUNT || "").toLowerCase().trim();
	if (!account || !allowed || Number(exp) < Date.now() || account !== allowed) return null;
	return account;
}

app.use("/api/*", async (c, next) => {
	const account = await sessionAccount(c);
	if (!account) return c.json({ error: "signed-out" }, 401);
	c.set("account", account);
	await next();
});

// ---------- MCP connections: approving and listing clients ----------

// Old address of the approval page; clients that read the metadata before Dec 11 21:15Z may still use it.
app.get("/authorize", (c) => c.redirect("/auth/authorize" + new URL(c.req.url).search));

app.get("/auth/authorize", async (c) => {
	const account = await sessionAccount(c);
	if (!account) {
		const u = new URL(c.req.url);
		return c.redirect("/auth/login?next=" + encodeURIComponent(u.pathname + u.search));
	}
	return showConsent(c.req.raw, c.env, account);
});

app.post("/auth/authorize", async (c) => {
	const account = await sessionAccount(c);
	if (!account) return c.text("Your sign-in to the app ran out. Go back to the app you were connecting and try again.", 401);
	return decideConsent(c.req.raw, c.env, account);
});

app.get("/api/connections", async (c) => {
	const list = await c.env.OAUTH_PROVIDER.listUserGrants(OWNER);
	const out = [];
	for (const g of list.items) {
		const client = await c.env.OAUTH_PROVIDER.lookupClient(g.clientId).catch(() => null);
		out.push({ id: g.id, client: client?.clientName || g.clientId, since: g.createdAt ? new Date(g.createdAt * 1000).toISOString() : null });
	}
	return c.json(out);
});

app.delete("/api/connections/:id", async (c) => {
	await c.env.OAUTH_PROVIDER.revokeGrant(c.req.param("id"), OWNER);
	return c.json({ ok: true });
});

app.onError((e, c) => {
	if (e instanceof NotSignedIn) return c.json({ error: "signed-out" }, 401);
	if (e instanceof Throttled) return c.json({ error: e.message }, 429);
	console.error(e);
	return c.json({ error: (e as Error).message }, 500);
});

async function state(c: C) {
	const { results: pages } = await c.env.DB.prepare(
		`SELECT p.page_id, p.title, p.web_url, p.last_pulled, p.hidden, s.name AS section, s.notebook,
			(SELECT COUNT(*) FROM items i WHERE i.page_id = p.page_id AND i.deleted = 0 AND i.hidden = 0 AND i.done = 0) AS open_count,
			(SELECT COUNT(*) FROM items i WHERE i.page_id = p.page_id AND i.deleted = 0 AND (i.dirty_text = 1 OR i.dirty_done = 1 OR i.pending_create = 1)) AS unsent
		 FROM pages p JOIN sections s ON s.id = p.section_id
		 WHERE s.tracked = 1 AND p.gone = 0 AND p.has_todos = 1
		 ORDER BY s.notebook, s.name, p.modified DESC`,
	).all();
	const { results: log } = await c.env.DB.prepare("SELECT at, kind, detail FROM sync_log ORDER BY id DESC LIMIT 5").all();
	return {
		account: c.get("account"),
		lastSync: await getSetting(c.env, "last_sync"),
		backoffUntil: (await backoffUntil(c.env)) || null,
		inkReader: !!(c.env.AZURE_VISION_ENDPOINT && c.env.AZURE_VISION_KEY),
		pages,
		log,
	};
}

app.get("/api/state", async (c) => c.json(await state(c)));

app.post("/api/sync", async (c) => {
	const body = await c.req.json<{ pageId?: string }>().catch(() => ({} as { pageId?: string }));
	const result = await runSync(c.env, { pageIds: body.pageId ? [body.pageId] : [] });
	return c.json({ result, state: await state(c) });
});

function publicItem(i: Item & { hidden?: number }) {
	return {
		id: i.id, text: i.text, done: i.done, heading: i.heading, position: i.position, conflictText: i.conflictText,
		unsent: i.dirtyDone || i.dirtyText || i.pendingCreate, ink: i.inkKey ? `/api/ink/${encodeURIComponent(i.inkKey)}` : null,
	};
}

app.get("/api/pages/:id", async (c) => {
	const id = c.req.param("id");
	const page = await c.env.DB.prepare("SELECT page_id, title, web_url, last_pulled FROM pages WHERE page_id = ?").bind(id).first();
	if (!page) return c.json({ error: "not found" }, 404);
	await c.env.DB.prepare("UPDATE pages SET last_viewed = ? WHERE page_id = ?").bind(now(), id).run();
	const { results } = await c.env.DB.prepare("SELECT id FROM items WHERE page_id = ? AND deleted = 0 AND hidden = 0").bind(id).all<{ id: string }>();
	const visible = new Set(results.map((r) => r.id));
	const items = (await itemsForPage(c.env, id)).filter((i) => visible.has(i.id)).map(publicItem);
	return c.json({ page, items });
});

app.get("/api/sections", async (c) => {
	const sections = await listSections(c.env);
	const { results } = await c.env.DB.prepare("SELECT id, tracked FROM sections").all<{ id: string; tracked: number }>();
	const tracked = new Map(results.map((r) => [r.id, !!r.tracked]));
	await c.env.DB.batch(sections.map((s) => c.env.DB.prepare(
		`INSERT INTO sections (id, name, notebook, tracked) VALUES (?1, ?2, ?3, 0) ON CONFLICT(id) DO UPDATE SET name = ?2, notebook = ?3`,
	).bind(s.id, s.displayName, s.parentNotebook?.displayName ?? "")));
	return c.json(sections.map((s) => ({ id: s.id, name: s.displayName, notebook: s.parentNotebook?.displayName ?? "", tracked: tracked.get(s.id) ?? false })));
});

app.put("/api/sections/:id", async (c) => {
	const { tracked } = await c.req.json<{ tracked: boolean }>();
	await c.env.DB.prepare("UPDATE sections SET tracked = ? WHERE id = ?").bind(tracked ? 1 : 0, c.req.param("id")).run();
	if (tracked) c.executionCtx.waitUntil(runSync(c.env));
	return c.json({ ok: true });
});

/** Change one item: tick/untick, new text, hide in the app, or dismiss a conflict note. */
app.patch("/api/items/:id", async (c) => {
	const it = await changeItem(c.env, c.executionCtx as ExecutionContext, c.req.param("id"), await c.req.json<ItemChange>());
	if (!it) return c.json({ error: "not found" }, 404);
	return c.json(publicItem(it));
});

/** New to-do. The app sends its own id so a retried request from the offline queue doesn't make a duplicate. */
app.post("/api/items", async (c) => {
	const b = await c.req.json<NewItem>();
	if (!b.pageId || !(b.text ?? "").trim()) return c.json({ error: "pageId and text are needed" }, 400);
	const { item, duplicate } = await addItem(c.env, c.executionCtx as ExecutionContext, b);
	return c.json(duplicate ? { id: item?.id ?? b.id, duplicate: true } : publicItem(item));
});

/** Handwriting picture in, stored key and text guesses out. */
app.post("/api/ink", async (c) => {
	const png = await c.req.arrayBuffer();
	if (png.byteLength < 100 || png.byteLength > 1_000_000) return c.json({ error: "picture too small or too large" }, 400);
	const sig = new Uint8Array(png.slice(0, 4));
	if (!(sig[0] === 0x89 && sig[1] === 0x50 && sig[2] === 0x4e && sig[3] === 0x47)) return c.json({ error: "PNG only" }, 400);
	const key = await storeInk(c.env, png);
	const rec = await recognize(c.env, png);
	return c.json({ key, ...rec });
});

app.get("/api/ink/:key{.+}", async (c) => {
	const key = decodeURIComponent(c.req.param("key"));
	if (!key.startsWith("ink/")) return c.notFound();
	const png = await loadInk(c.env, key);
	if (!png) return c.notFound();
	return new Response(png, { headers: { "Content-Type": "image/png", "Cache-Control": "private, max-age=31536000, immutable" } });
});

app.post("/api/pages/:id/refresh", async (c) => {
	await pullPage(c.env, c.req.param("id"));
	return c.json({ ok: true });
});

// Everything else is the app shell.
app.all("*", (c) => c.env.ASSETS.fetch(c.req.raw));

/** /mcp, reached only with a valid token from this Worker's OAuth (the provider checks it first). */
const mcpFetch: ExportedHandlerFetchHandler<OAuthEnv> = async (req, env, ctx) => {
	const props = (ctx as ExecutionContext & { props?: { account?: string } }).props;
	const allowed = (env.ALLOWED_ACCOUNT || "").toLowerCase().trim();
	if (!allowed || props?.account !== allowed) return new Response("Forbidden", { status: 403 });
	return handleMcp(req, env, ctx);
};

export default {
	fetch: (req: Request, env: OAuthEnv, ctx: ExecutionContext) => provider(env, mcpFetch, app.fetch).fetch(req, env, ctx),
	async scheduled(_e: ScheduledController, env: Env, ctx: ExecutionContext) {
		const signedIn = await env.DB.prepare("SELECT 1 FROM auth WHERE id = 1").first();
		if (signedIn) ctx.waitUntil(runSync(env));
	},
} satisfies ExportedHandler<OAuthEnv>;
