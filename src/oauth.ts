/**
 * OAuth for the MCP endpoint. This Worker is its own authorization server:
 * an MCP client (e.g. Claude) registers itself, sends you to /authorize, and you approve it there
 * while signed in to this app with your Microsoft account. The client never sees your Microsoft tokens;
 * it gets its own token that only works on /mcp.
 */
import { AuthorizationError, CimdFetchError, OAuthProvider, type ConsentDescription, type OAuthHelpers } from "@cloudflare/workers-oauth-provider";
import type { Env } from "./env";

export const SCOPE = "onenote";
/** Grant owner id. Not the email address, because the library puts it in the code sent to the client. */
export const OWNER = "owner";
export type OAuthEnv = Env & { OAUTH_KV: KVNamespace; OAUTH_PROVIDER: OAuthHelpers };

let cached: { url: string; provider: OAuthProvider<OAuthEnv> } | null = null;

export function provider(env: Env, apiFetch: ExportedHandlerFetchHandler<OAuthEnv>, defaultFetch: ExportedHandlerFetchHandler<OAuthEnv>) {
	if (cached?.url === env.PUBLIC_URL) return cached.provider;
	const p = new OAuthProvider<OAuthEnv>({
		apiRoute: "/mcp",
		apiHandler: { fetch: apiFetch },
		defaultHandler: { fetch: defaultFetch },
		// Under /auth/ so the app's first service worker (which skipped only /api/ and /auth/) can't serve a stale copy.
		authorizeEndpoint: "/auth/authorize",
		tokenEndpoint: "/oauth/token",
		clientRegistrationEndpoint: "/oauth/register",
		scopesSupported: [SCOPE, "offline_access"],
		requiredScopes: [SCOPE],
		resourceMetadata: { resource: env.PUBLIC_URL + "/mcp", authorization_servers: [env.PUBLIC_URL] },
		accessTokenTTL: 3600,
		// A connection stays approved while it's used at least every 60 days.
		refreshTokenIdleTTL: 60 * 86_400,
		refreshTokenTTL: 365 * 86_400,
		clientRegistrationTTL: 365 * 86_400,
	});
	cached = { url: env.PUBLIC_URL, provider: p };
	return p;
}

const esc = (v: string) => v.replace(/[&<>"']/g, (ch) => `&#${ch.charCodeAt(0)};`);

function page(title: string, body: string) {
	return `<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>${esc(title)}</title>
<style>@font-face{font-family:"DM Sans";src:url("/dm-sans.woff2") format("woff2");font-weight:100 1000;font-display:swap}
body{font:16px/1.5 "DM Sans",system-ui,-apple-system,"Segoe UI",Roboto,sans-serif;max-width:32rem;margin:3rem auto;padding:0 1.25rem;color:#1d1d1f;background:#fafaf7}
@media(prefers-color-scheme:dark){body{color:#eee;background:#1b1b1d}.box{background:#26262a!important;border-color:#3a3a3f!important}}
h1{font-size:1.35rem;line-height:1.3;margin:0 0 1rem}.box{background:#fff;border:1px solid #e3e3de;border-radius:12px;padding:1rem 1.1rem;margin:1rem 0}
.warn{color:#b3261e;font-weight:600}button{font:inherit;padding:.6rem 1.2rem;border-radius:5px;border:1px solid #888;background:transparent;color:inherit;cursor:pointer}
button.primary{background:#245bb3;border-color:#245bb3;color:#fff}.row{display:flex;gap:.6rem;margin-top:1.2rem}small{opacity:.75}
@media(prefers-color-scheme:dark){body{background:#101b30;color:#eff6ff}.box{background:#182943!important}button.primary{background:#8bbbff;color:#101b30}.warn{color:#ffd08c}}</style></head><body>${body}</body></html>`;
}

function consentPage(d: ConsentDescription, handle: string, account: string) {
	const who = d.clientDomain
		? `Published by <strong>${esc(d.clientDomain)}</strong>.`
		: "This app registered itself, so its name isn't verified.";
	return page(`Allow ${d.clientName}?`, `
<h1>Allow <strong>${esc(d.clientName)}</strong> to read and edit your OneNote?</h1>
<div class="box">
<p>It will be able to read every notebook, rename pages, change or remove content on pages, make pages, and check off or add to-dos in this app, as <strong>${esc(account)}</strong>.</p>
<p>${who} Access goes to <strong>${esc(d.redirectHost)}</strong>.</p>
${d.redirectIsLoopback ? '<p class="warn">This sends access to an app on your computer. Continue only if you just started connecting it yourself.</p>' : ""}
</div>
<form method="post" action="/auth/authorize">
<input type="hidden" name="handle" value="${esc(handle)}">
<div class="row"><button class="primary" name="decision" value="approve">Allow</button><button name="decision" value="deny">Deny</button></div>
</form>
<p><small>You can disconnect it any time under Connected apps in the app's Settings.</small></p>`);
}

function errorPage(msg: string, status = 400) {
	return new Response(page("Can't connect", `<h1>Can't connect</h1><p>${esc(msg)}</p><p><small>Go back to the app you were connecting and try again.</small></p>`), {
		status, headers: { "Content-Type": "text/html; charset=utf-8" },
	});
}


/** GET /authorize. `account` is the signed-in app account (caller already checked it). */
export async function showConsent(raw: Request, env: OAuthEnv, account: string): Promise<Response> {
	const oauth = env.OAUTH_PROVIDER;
	try {
		const req = await oauth.parseAuthRequest(raw);
		const details = await oauth.describeConsent(req);
		const consent = await oauth.beginConsent(req);
		consent.headers.set("Content-Type", "text/html; charset=utf-8");
		return new Response(consentPage(details, consent.handle, account), { headers: consent.headers });
	} catch (e) {
		return authError(e);
	}
}

/** POST /authorize: Allow or Deny. */
export async function decideConsent(raw: Request, env: OAuthEnv, account: string): Promise<Response> {
	const oauth = env.OAUTH_PROVIDER;
	try {
		const form = await raw.formData();
		const handle = String(form.get("handle") ?? "");
		if (form.get("decision") !== "approve") {
			const denied = await oauth.denyConsent(raw, handle);
			return new Response(null, { status: 302, headers: denied.headers });
		}
		const approved = await oauth.approveConsent(raw, handle, { scope: [SCOPE, "offline_access"] });
		const { redirectTo } = await oauth.completeAuthorization({
			request: approved.request,
			userId: OWNER,
			metadata: { approvedAt: new Date().toISOString() },
			scope: approved.request.scope.length ? approved.request.scope : [SCOPE],
			props: { account },
		});
		approved.headers.set("Location", redirectTo);
		return new Response(null, { status: 302, headers: approved.headers });
	} catch (e) {
		return authError(e);
	}
}

function authError(e: unknown): Response {
	if (e instanceof AuthorizationError && e.redirectTo) return Response.redirect(e.redirectTo, 302);
	if (e instanceof AuthorizationError) return errorPage(e.description ?? "This request isn't valid.");
	if (e instanceof CimdFetchError) return errorPage("This app could not be verified.");
	throw e;
}
