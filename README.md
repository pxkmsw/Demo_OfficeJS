# Excel Dashboard Tool — Office Add-in

A Task Pane Office Add-in for Excel that transforms raw spreadsheet data into interactive dashboards with revenue calculations, margin analysis, and visualizations. This repository is an Office.js add-in scaffolded for local development with webpack and the Office Add-in toolchain.

**Key features**
- Adds a taskpane UI for transforming Excel data.
- Provides ribbon commands and a taskpane entry point.
- Local dev server with HTTPS for sideloading and debugging in Office desktop apps.

**Requirements**
- Node.js (LTS recommended)
- npm (bundled with Node.js)
- Office desktop app for debugging (e.g., Excel desktop) or Office on the web

Getting started
-----------------

1. Install dependencies:

```bash
npm install
```

2. Start the dev server (serves assets on https://localhost:3000):

```bash
npm run dev-server
```

3. In another terminal, start debugging and sideload the add-in into Excel (desktop):

```bash
npm run start:desktop:excel
```

Project scripts (from package.json)
----------------------------------

- `npm run build` — build for production with webpack.
- `npm run build:dev` — build in development mode.
- `npm run dev-server` — start webpack dev server (https://localhost:3000).
- `npm run watch` — webpack in watch mode.
- `npm run start` — run `office-addin-debugging start manifest.xml` (generic start).
- `npm run start:desktop:excel` — shortcut to start debugging and sideload into Excel desktop.
- `npm run stop` — stops the debugging session started by `office-addin-debugging`.
- `npm run lint` / `npm run lint:fix` — linting via `office-addin-lint`.
- `npm run prettier` — run configured Prettier via `office-addin-prettier-config`.
- `npm run validate` / `npm run validate:json` — validate the XML/JSON manifest.

Local manifest and endpoints
----------------------------

This project includes both `manifest.xml` and `manifest.json` used for different deployment/validation flows. During development, the add-in points to local pages served by the dev server at `https://localhost:3000`:

- Taskpane: `https://localhost:3000/taskpane.html`
- Commands page: `https://localhost:3000/commands.html`

The manifest(s) contain the add-in id, ribbon configuration, and references to the hosted pages. To run the add-in locally you typically keep the dev server running and start the debugging/sideload command.

Project structure (important files)
----------------------------------

- `manifest.xml` — Office Add-in XML manifest used for sideloading and debugging. See the `VersionOverrides` section for ribbon/button definitions.
- `manifest.json` — Alternate JSON manifest included for validation and non-XML workflows.
- `package.json` — scripts, dependencies, and devDependencies used by the project.
- `webpack.config.js` — webpack build configuration and dev server settings.
- `src/taskpane/taskpane.html` — task pane HTML entry.
- `src/taskpane/taskpane.ts` — task pane TypeScript logic.
- `src/commands/commands.html` — commands UI page.
- `src/commands/commands.ts` — commands runtime logic and functions called from the ribbon.

Additional developer utilities
-----------------------------

- Local HTTPS dev certificates: `office-addin-dev-certs` is available if you need to install dev certs.
- Debugging and sideloading: `office-addin-debugging` is used by `npm run start` and the platform-specific shortcuts.

Tips for debugging
------------------

- Ensure the dev server is running and reachable on `https://localhost:3000`.
- If Excel won't load the manifest or pages, re-run `npm run start:desktop:excel` after the dev server is up.
- Use browser developer tools (Edge/Chrome) to debug web pages when using Office on the web or the embedded browser in desktop Office.

Contributing
------------

If you want to contribute, open an issue or create a PR. Keep changes focused and provide tests or manual verification steps for UI/logic changes.

License
-------

This project is MIT licensed. See `package.json` for the declared license.

Where to find things
---------------------

- Manifest (XML): manifest.xml in repository root.
- Manifest (JSON): manifest.json in repository root.
- Build configuration: webpack.config.js in repository root.
- Taskpane source: src/taskpane/taskpane.ts and src/taskpane/taskpane.html.
- Commands source: src/commands/commands.ts and src/commands/commands.html.

Next steps I can help with
--------------------------
- Run the dev server and start debugging locally.
- Add quick start instructions for sideloading into Excel Web or Teams.
- Expand README with architecture diagrams or API references.

---

Generated from repository metadata on January 11, 2026.
