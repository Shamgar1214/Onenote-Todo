# Recover a signed-out Todo workspace

Code commit `428e9fb` on `fix/visible-signed-out` was pushed as [PR #8](https://github.com/Shamgar1214/Onenote-Todo/pull/8) against main. Verified locally. Awaiting review, unmerged and undeployed. No installer or Worker changes.

## Decisions

- Keep the existing privacy screen. `public/app.js`, `public/index.html` and `public/app.css` explain sign-out and offer **Sign back in**. Lost connections and service issues offer **Try again**.
- The original tab keeps the draft, hides the handwriting dialog, pauses the queue and verifies the account on return. The Microsoft login tab only checks state and signals completion. It never starts the outbox. Authentication, cookie lifetime and consent rules stay unchanged.
- `public/sw.js` advances the app shell cache to v3. `test/outbox.test.ts` exercises the real client with simulated login, connection loss, queued writes and draft recovery.

## Checks

- `npm ci --ignore-scripts --no-audit --no-fund --maxsockets=1 --prefer-offline --fetch-retries=1` installed locked dependencies.
- `npm test -- --maxWorkers=1 --no-file-parallelism` passed 57 tests across six files.
- `npm run type-check`, `node --check public/app.js`, `node --check public/sw.js` and Git whitespace checks passed.
- Read-only comparison of deployed public files with base `03c4fe2` found matching service worker code. The deployed HTML, CSS and app script predate main's mobile sync indicators and outbox retry handling.

Release approved. Reconciled main's updated style, dropdown and font from #7. Both branches used cache v3, so the combined app shell uses v4 with all assets preserved. Rechecked 57 tests, TypeScript, client syntax and whitespace. Real sign-in, installed PWA storage sharing and service worker upgrade remain untested.
