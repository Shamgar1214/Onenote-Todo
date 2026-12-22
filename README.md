# onenote-todo

A to-do app that stays in two-way sync with Microsoft OneNote, and doubles as a remote [Model Context Protocol](https://modelcontextprotocol.io) server so Claude (or any MCP client) can read and edit OneNote and Microsoft To Do. It runs as one Cloudflare Worker with a D1 database, inside Cloudflare's free tier.

- Every OneNote page with to-do checkboxes becomes a group in the app. Tick, edit or add a to-do on either side and it shows up on the other.
- Write a to-do by hand with a pen or finger; it's turned into text, and the handwriting can ride along as a picture in OneNote.
- Installable PWA that works offline. Changes made without a connection go out when you're back online.
- Claude connects over MCP with its own OAuth grant and never sees the Microsoft tokens.

<!-- Screenshot: add docs/app.png (the app on a phone) and docs/claude.png (Claude editing a OneNote page through /mcp), then replace this comment with the two images -->

## Architecture

```
Phone / PC (PWA)  ──►  Cloudflare Worker (Hono)  ──►  Microsoft Graph (OneNote, To Do)
  offline cache          D1: pages, to-dos, sync state, ink, encrypted refresh token
  outbox + ink pad       cron every 5 min: pull changed pages, push unsent edits
                         Azure AI Vision (optional): handwriting to text
Claude (MCP client) ──►  /mcp  (OAuth 2.1 via workers-oauth-provider, grants in KV)
```

**Sync design.** OneNote has no change notifications, so the Worker polls: every 5 minutes it lists pages in the tracked sections and re-reads the ones that changed, plus any page opened in the last 30 minutes because OneNote's modified time can lag. Edits from the app are written immediately: the Worker reads the page fresh, merges, and sends one PATCH, with a per-page lock so writes never interleave.

**Matching and conflicts.** The app tags each to-do it writes with its own `data-id`, which OneNote preserves; to-dos created in OneNote are matched by OneNote's ids, then by text. If the same to-do's text changed in both places, OneNote's version wins and the app shows yours beside it with "Use mine" and "Keep OneNote's". Ticking a box touches only the box, so formatting in OneNote is left alone.

**Auth.** Sign-in is Microsoft OAuth with PKCE, limited to one allowed account. The refresh token is stored AES-GCM encrypted; session cookies are HMAC-signed. The MCP endpoint is a separate OAuth 2.1 server: each client is approved once on an `/authorize` page, gets a token that only works on `/mcp`, and can be disconnected from the app's settings.

**Scope degradation.** The app records which Graph scopes Microsoft actually granted and refreshes with only those, so OneNote sync keeps working on an older sign-in without To Do access, and the To Do tools explain how to re-consent.

**Outlook contacts (optional).** `/auth/login?contacts=1` also asks for `Contacts.Read` (read-only). A normal sign-in never asks for it unless it was approved before. The projects planner uses it for "Import from Outlook" on its Contacts page, over its service binding (`src/contacts.ts`); there is no HTTP route or MCP tool for contacts, and nothing is stored.

## MCP tools

| Area | Tools |
|---|---|
| OneNote navigation | `list_notebooks`, `list_sections`, `list_pages`, `find_pages`, `read_page` |
| OneNote editing | `rename_page`, `replace_element`, `delete_element`, `add_to_page`, `create_page` |
| App to-dos | `list_todos`, `set_todo`, `add_todo`, `sync_now` |
| Microsoft To Do | `todo_list_lists`, `todo_list_tasks`, `todo_create_task`, `todo_update_task`, `todo_delete_task` |

`read_page` returns OneNote's HTML with element ids; because OneNote changes ids after every edit, the server instructions tell the client to read again before each edit.

## Testing

`npm test` runs Vitest suites for the OneNote HTML parser, the merge rules and the To Do tools, against `dev/mock-graph.mjs`, a fake Graph built from Microsoft's API docs. `dev/e2e.sh` drives the full sync loop end to end against the same mock through `wrangler dev`.

```bash
npm install
npm test
```

## Deploy your own

1. **Microsoft app registration** (entra.microsoft.com → App registrations): personal accounts, Web redirect URI `https://onenote-todo.<your-subdomain>.workers.dev/auth/callback`, and a client secret. Delegated permissions: `Notes.ReadWrite`, `Tasks.ReadWrite`, `User.Read`, `offline_access`, and `Contacts.Read` if the planner should import Outlook contacts.
2. **Cloudflare resources**: `npx wrangler d1 create onenote-todo` and `npx wrangler kv namespace create OAUTH_KV`, then paste both ids into `wrangler.jsonc`.
3. **Config**: in `wrangler.jsonc` set `PUBLIC_URL`, `ALLOWED_ACCOUNT` (the Microsoft account your OneNote is on) and `MS_CLIENT_ID`. Set your time zone in `src/mstodo.ts`.
4. **Secrets**: `npx wrangler secret put MS_CLIENT_SECRET` and `npx wrangler secret put SESSION_SECRET` (a long random string).
5. `npm run db:migrate:remote && npm run deploy`, open the address, sign in, and pick the OneNote sections to track in Settings.
6. Optional handwriting recognition: create an Azure Computer Vision resource (free F0 tier), set `AZURE_VISION_ENDPOINT`, and add the `AZURE_VISION_KEY` secret.
7. To use it from Claude, add a custom connector at `https://onenote-todo.<your-subdomain>.workers.dev/mcp`.

## Limits

- OneNote's API can't delete a paragraph, so "Hide" hides a to-do in the app only, and `delete_element` replaces an element with nothing.
- OneNote's API can't write ink strokes, so handwriting goes in as text plus an optional picture.
- OneNote to app takes up to 5 minutes (immediate for the page you have open); app to OneNote is immediate.
- Only items with OneNote's To Do tag show, from the 50 most recently changed pages per section.
- Handwriting pictures are stored in D1 rather than R2 to stay on the free tier.

## Stack

TypeScript · Cloudflare Workers · D1 · Workers KV · Cron Triggers · Hono · MCP SDK · OAuth 2.1 / PKCE · Microsoft Graph · Vitest · vanilla JS PWA
