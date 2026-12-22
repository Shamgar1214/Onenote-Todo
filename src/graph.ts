/**
 * Microsoft sign-in and the few OneNote calls this app makes, for one personal Microsoft account.
 */
import { decrypt, encrypt } from "./crypto";
import type { Env } from "./env";

/** What the app had before To Do. A refresh never asks for more than was granted, so these keep working on an old sign-in. */
export const BASE_SCOPES = "offline_access User.Read Notes.ReadWrite";
export const TASKS_SCOPE = "Tasks.ReadWrite";
/** Asked for at sign-in. */
export const SCOPES = `${BASE_SCOPES} ${TASKS_SCOPE}`;
/** Read-only contacts for the planner's import. Never part of a normal sign-in: asked for only at /auth/login?contacts=1. */
export const CONTACTS_SCOPE = "Contacts.Read";
const SCOPES_KEY = "ms_scopes";

/** "https://graph.microsoft.com/Notes.ReadWrite openid" -> ["notes.readwrite", "openid"] */
function normScopes(s: string): string[] {
	return s.split(/\s+/).filter(Boolean).map((x) => x.replace(/^https:\/\/graph\.microsoft\.com\//i, "").toLowerCase());
}

async function grantedScopes(env: Env): Promise<string[] | null> {
	const r = await env.DB.prepare("SELECT value FROM settings WHERE key = ?").bind(SCOPES_KEY).first<{ value: string }>();
	return r ? normScopes(r.value) : null;
}

/** True when the stored Microsoft sign-in includes To Do access. */
export async function hasTasksScope(env: Env): Promise<boolean> {
	return (await grantedScopes(env))?.includes(TASKS_SCOPE.toLowerCase()) ?? false;
}

/** True when the stored Microsoft sign-in may read Outlook contacts. */
export async function hasContactsScope(env: Env): Promise<boolean> {
	return (await grantedScopes(env))?.includes(CONTACTS_SCOPE.toLowerCase()) ?? false;
}

/** What a sign-in asks for. Contacts stays in once approved, so signing in again doesn't quietly drop it. */
export async function signInScopes(env: Env, contacts: boolean): Promise<string> {
	return contacts || (await hasContactsScope(env)) ? `${SCOPES} ${CONTACTS_SCOPE}` : SCOPES;
}

export class NeedsTasksConsent extends Error {
	constructor(env: Env) {
		super(`Microsoft To Do isn't approved for this app yet. Sign in again at ${env.PUBLIC_URL}/auth/login and approve To Do access, then try again.`);
	}
}
const GRAPH = "https://graph.microsoft.com/v1.0";

export function authority(env: Env) {
	return `https://login.microsoftonline.com/${env.MS_TENANT || "consumers"}/oauth2/v2.0`;
}

export class Throttled extends Error {
	constructor(public retryAfterMs: number) {
		super(`OneNote is throttling; retry in ${Math.round(retryAfterMs / 1000)}s`);
	}
}
export class NotSignedIn extends Error {
	constructor() {
		super("Not signed in to Microsoft");
	}
}

interface TokenResponse {
	access_token: string;
	refresh_token?: string;
	expires_in: number;
	scope?: string;
	error?: string;
	error_description?: string;
}

/** Microsoft said no to what was asked for, as opposed to a network error or an outage. */
class Refused extends Error {}
const REFUSALS = new Set(["invalid_grant", "invalid_scope", "consent_required", "interaction_required"]);

export async function exchangeCode(env: Env, code: string, verifier: string, scope = SCOPES): Promise<TokenResponse> {
	const t = await tokenCall(env, { grant_type: "authorization_code", code, code_verifier: verifier, redirect_uri: env.PUBLIC_URL + "/auth/callback" }, scope);
	if (!t.scope) t.scope = scope; // Microsoft normally says what was granted; if not, assume what we asked for
	return t;
}

async function tokenCall(env: Env, params: Record<string, string>, scope = SCOPES): Promise<TokenResponse> {
	const body = new URLSearchParams({ client_id: env.MS_CLIENT_ID, client_secret: env.MS_CLIENT_SECRET, scope, ...params });
	const r = await fetch(authority(env) + "/token", { method: "POST", body });
	const j = (await r.json()) as TokenResponse;
	if (!r.ok || j.error) throw new (REFUSALS.has(j.error ?? "") ? Refused : Error)(`Microsoft sign-in failed: ${j.error ?? r.status} ${j.error_description ?? ""}`.trim());
	return j;
}

export async function saveTokens(env: Env, account: string, t: TokenResponse, previousRefresh?: string) {
	const refresh = t.refresh_token ?? previousRefresh;
	if (!refresh) throw new Error("Microsoft did not return a refresh token (is offline_access granted?)");
	await env.DB.prepare(
		`INSERT INTO auth (id, account, refresh_enc, access_token, access_exp) VALUES (1, ?1, ?2, ?3, ?4)
		 ON CONFLICT(id) DO UPDATE SET account = ?1, refresh_enc = ?2, access_token = ?3, access_exp = ?4`,
	).bind(account, await encrypt(env.SESSION_SECRET, refresh), t.access_token, Date.now() + (t.expires_in - 120) * 1000).run();
	if (t.scope) {
		await env.DB.prepare("INSERT INTO settings (key, value) VALUES (?1, ?2) ON CONFLICT(key) DO UPDATE SET value = ?2").bind(SCOPES_KEY, t.scope).run();
	}
}

async function accessToken(env: Env, forceRefresh = false): Promise<string> {
	const row = await env.DB.prepare("SELECT account, refresh_enc, access_token, access_exp FROM auth WHERE id = 1").first<{
		account: string; refresh_enc: string; access_token: string | null; access_exp: number | null;
	}>();
	if (!row) throw new NotSignedIn();
	if (!forceRefresh && row.access_token && row.access_exp && row.access_exp > Date.now()) return row.access_token;
	const refresh = await decrypt(env.SESSION_SECRET, row.refresh_enc);
	// Ask only for what this sign-in was granted: asking for an unapproved scope (To Do, on a sign-in from before it was added)
	// makes Microsoft refuse the whole refresh, which would stop OneNote sync too.
	const granted = await grantedScopes(env);
	const base = granted?.includes(TASKS_SCOPE.toLowerCase()) ? SCOPES : BASE_SCOPES;
	// If contacts or To Do access was taken back on Microsoft's side, step down one at a time and keep the rest going.
	// Only on a refusal: after a passing outage, asking for less would save the smaller set and lose access for good.
	const contacts = granted?.includes(CONTACTS_SCOPE.toLowerCase()) ? ` ${CONTACTS_SCOPE}` : "";
	const tries = [...new Set([base + contacts, base, BASE_SCOPES + contacts, BASE_SCOPES])];
	let t: TokenResponse | undefined;
	for (const [i, scope] of tries.entries()) {
		try {
			t = await tokenCall(env, { grant_type: "refresh_token", refresh_token: refresh }, scope);
			if (i > 0 && !t.scope) t.scope = scope;
			break;
		} catch (e) {
			if (!(e instanceof Refused) || i === tries.length - 1) throw e;
		}
	}
	if (!t) throw new NotSignedIn();
	await saveTokens(env, row.account, t, refresh);
	return t.access_token;
}

/** One Graph call with the stored token. Refreshes once on 401; turns 429/503 into Throttled. */
export async function graph(env: Env, path: string, init: RequestInit = {}, token?: string): Promise<Response> {
	let tok = token ?? (await accessToken(env));
	for (let attempt = 0; attempt < 2; attempt++) {
		const r = await fetch(path.startsWith("http") ? path : (env.GRAPH_BASE || GRAPH) + path, {
			...init,
			headers: { ...(init.headers as Record<string, string>), Authorization: `Bearer ${tok}` },
		});
		if (r.status === 401 && attempt === 0 && !token) {
			tok = await accessToken(env, true);
			continue;
		}
		if (r.status === 429 || r.status === 503) {
			const ra = Number(r.headers.get("Retry-After"));
			// OneNote's 429s often carry no Retry-After; back off two minutes then.
			throw new Throttled(Number.isFinite(ra) && ra > 0 ? ra * 1000 : 120_000);
		}
		return r;
	}
	throw new Error("unreachable");
}

async function json<T>(r: Response, what: string): Promise<T> {
	if (!r.ok) throw new Error(`${what} failed: ${r.status} ${(await r.text()).slice(0, 300)}`);
	return (await r.json()) as T;
}

export async function me(env: Env, token: string) {
	return json<{ userPrincipalName?: string; mail?: string; displayName?: string }>(await graph(env, "/me?$select=userPrincipalName,mail,displayName", {}, token), "Reading your account");
}

export interface SectionInfo { id: string; displayName: string; parentNotebook?: { displayName: string } }
export async function listSections(env: Env): Promise<SectionInfo[]> {
	const out: SectionInfo[] = [];
	let url: string | undefined = "/me/onenote/sections?$select=id,displayName&$expand=parentNotebook($select=displayName)&$top=100";
	while (url) {
		const j: { value: SectionInfo[]; "@odata.nextLink"?: string } = await json(await graph(env, url), "Listing OneNote sections");
		out.push(...j.value);
		url = j["@odata.nextLink"];
	}
	return out;
}

export interface PageInfo { id: string; title: string; lastModifiedDateTime: string; links?: { oneNoteWebUrl?: { href: string } } }
/** Newest-changed pages of a section (up to `top`). */
export async function listPages(env: Env, sectionId: string, top = 50): Promise<PageInfo[]> {
	const j = await json<{ value: PageInfo[] }>(
		await graph(env, `/me/onenote/sections/${encodeURIComponent(sectionId)}/pages?$select=id,title,lastModifiedDateTime,links&$orderby=lastModifiedDateTime desc&$top=${top}`),
		"Listing pages",
	);
	return j.value;
}

export async function pageContent(env: Env, pageId: string): Promise<string> {
	const r = await graph(env, `/me/onenote/pages/${encodeURIComponent(pageId)}/content?includeIDs=true`);
	if (r.status === 404) throw new PageGone(pageId);
	if (!r.ok) throw new Error(`Reading page failed: ${r.status} ${(await r.text()).slice(0, 300)}`);
	return r.text();
}

export class PageGone extends Error {
	constructor(public pageId: string) {
		super("Page no longer exists in OneNote");
	}
}

/** PATCH page content. Images go as extra multipart parts referenced by name:<part> in the commands. */
export async function patchPage(env: Env, pageId: string, commands: unknown[], parts: Map<string, Blob> = new Map()): Promise<void> {
	const path = `/me/onenote/pages/${encodeURIComponent(pageId)}/content`;
	let r: Response;
	if (parts.size === 0) {
		r = await graph(env, path, { method: "PATCH", headers: { "Content-Type": "application/json" }, body: JSON.stringify(commands) });
	} else {
		const form = new FormData();
		form.append("Commands", new Blob([JSON.stringify(commands)], { type: "application/json" }));
		for (const [name, blob] of parts) form.append(name, blob, name + ".png");
		r = await graph(env, path, { method: "PATCH", body: form });
	}
	if (r.status !== 204 && !r.ok) throw new Error(`Updating OneNote failed: ${r.status} ${(await r.text()).slice(0, 300)}`);
}
