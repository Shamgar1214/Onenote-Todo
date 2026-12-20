# Agent instructions

## Installers

- Whenever you build or publish an installer or release for Josiah (Windows .exe/.msi, macOS app, Android APK, Linux package, browser extension, or anything else he installs), register it in the planner's Installers list so he can find it from any device. This is in addition to any other delivery rule, such as copying APKs to OneDrive `AndroidInstallers`.
- Register it with `PUT https://projects-tracker.josiahtgrindrod.workers.dev/api/projects/<project-id>/installers`, sending the headers `CF-Access-Client-Id` and `CF-Access-Client-Secret` (your own "Planner API service token: <Agent>" entry in Nutcracker) and `X-Actor: <your agent name>`.
- The JSON body is one installer, `{"url", "label"?, "version"?, "platform"?, "released_at"? (YYYY-MM-DD, defaults to today), "size_bytes"?}`, or several as `{"installers": [...]}`. Installers are matched by URL, so sending the same file again updates it. A new version (new URL) becomes the current one for its platform. `platform` is guessed from the file extension if you leave it out.
- Project ids are the slugs from `GET /api/projects`. To check what's listed, use `GET /api/installers/current` (all projects) or `GET /api/projects/<id>/installers`.
- GitHub release assets on repos the planner tracks are picked up by its daily sync. Still send the PUT for anything hosted elsewhere, or to give a file a proper label and version.
- If you can't register it (no planner token, or the project isn't in the planner), tell Josiah instead of skipping it quietly.
