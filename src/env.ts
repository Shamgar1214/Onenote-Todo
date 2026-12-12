export interface Env {
	DB: D1Database;
	ASSETS: Fetcher;

	/** Public address of this Worker, no trailing slash. The Microsoft redirect URI is PUBLIC_URL + "/auth/callback". */
	PUBLIC_URL: string;
	/** The one Microsoft account allowed to sign in (your Outlook.com / live.com address). */
	ALLOWED_ACCOUNT: string;
	/** Application (client) ID of your Microsoft app registration. */
	MS_CLIENT_ID: string;
	/** "consumers" for a personal Microsoft account. */
	MS_TENANT?: string;
	/** Optional: Azure AI Vision endpoint for handwriting recognition, e.g. https://<name>.cognitiveservices.azure.com */
	AZURE_VISION_ENDPOINT?: string;

	// Secrets (Cloudflare dashboard → Worker → Settings → Variables and Secrets, or `wrangler secret put`):
	MS_CLIENT_SECRET: string;
	/** Long random string. Signs your sign-in cookie and encrypts the stored Microsoft refresh token. */
	SESSION_SECRET: string;
	/** Optional: key for AZURE_VISION_ENDPOINT. */
	AZURE_VISION_KEY?: string;
	/** Local testing only: point Graph calls at a mock server. Leave unset in production. */
	GRAPH_BASE?: string;
}
