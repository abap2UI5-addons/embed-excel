# AGENTS.md — embed-excel

Single source of truth for agents working on **abap2UI5 for Excel**: an
Office add-in (task pane) that runs abap2UI5 apps in Microsoft Excel with the
real abap2UI5 UI5 frontend, and lets them read and write the workbook
through the community control `z2ui5_cci.cc.ExcelBridge` of
abap2UI5-addons/custom-controls. `CLAUDE.md`
next to this file is a pointer at it, nothing more. README.md is the
documentation for admins and app developers; keep it in step with every
change.

**Language:** English for all code, comments, docs, commit messages, PRs.

## What this repository is

A source repository (abap2UI5 CONVENTIONS §1), pulled into SAP systems with
abapGit. It holds:

- the **host page** - the task pane's document: Office.js, the system's UI5
  and the abap2UI5 app embedded with `z2ui5.embed.Container`
  (`@abap2ui5/embed-control`) - as the BSP application `Z2UI5_XL`;
- the **demo app** `Z2UI5_CL_XL_DEMO`;
- the **manifest** template and its generator (`npm run manifest`);
- the tests: Node tests and a Playwright smoke test against a stand-in for
  Office.js.

Three things are **not** here and must not be copied in:

- **The control.** `z2ui5_cci.cc.ExcelBridge` is abap2UI5-addons/
  custom-controls' (`app/webapp/cc/ExcelBridge.js`, builder
  `z2ui5_cl_cci_excel_bridge`); it moved there from the abap2UI5 frontend
  (`z2ui5.cc.ExcelBridge`, pull request #2847, released with 1.147.0) on
  2026-12-12, with the same attributes and events. A change to what it does
  is a pull request there; do not work around it in the host page, and do
  not commit a copy for the smoke test - `npm run e2e:build` fetches the
  addon's control modules at the commit `test/e2e/build-backend.mjs` pins
  (`CUSTOM_CONTROLS_COMMIT`; move it with the addon), and `server.mjs`
  serves them where a system without the addon's classes looks for them.
  The demo works only on a system with custom-controls installed - say so
  wherever the installation is described.
- **The abap2UI5 frontend.** The embed control loads it from the system
  (`<endpoint>?z2ui5-bundle`); nothing here pins or vendors it.
- **The embed control's source.** `src/02` carries a copy of
  `@abap2ui5/embed-control` because a BSP has to - generated from
  `node_modules`, in the version `package-lock.json` names, never edited.

## Layout

| Path | |
|---|---|
| `webapp/` | The host page, the source of the BSP: `index.html`, `host.js` (the UI5 module that starts the app), `office_init.js` and `history_cache.js` (around Office.js), `logon.js` (the session check and the logon in a window - the same file in embed-teams), `auth.html` / `auth.js` (the logon page the dialog shows, plain DOM), `host.css`, `commands.html` (the manifest's FunctionFile) |
| `src/01/` | `Z2UI5_CL_XL_DEMO`, the demo app |
| `src/02/` | **Generated**: the BSP `Z2UI5_XL` (pages, page directory, `UI5RepositoryPathMapping.xml`), its two ICF nodes, `package.devc.xml` - `npm run bsp` |
| `manifest/` | `manifest.template.xml` and the icons it points at (`icons/icon-<size>.png`) |
| `scripts/build-bsp.mjs` | `webapp/` + the embed control -> `src/02` (`npm run bsp`, `bsp:check`), or -> `dist/` (`npm run dist`) |
| `scripts/manifest.mjs` | The manifest generator (`npm run manifest -- --host ...`) |
| `test/*.test.mjs` | Node tests: the manifest, the BSP format, the host page rules, `logon.js` (`npm test`) |
| `test/e2e/` | The Playwright smoke test: `server.mjs` (one origin like the system: the BSP as delivered, `@abap2ui5/node-runtime` with the demo, UI5 from npm, the control modules of custom-controls), `office-stub.js`, `addin.spec.mjs`, `build-backend.mjs` |
| `examples/approuter/` | Serving the host page without a BSP - documented, not tested |
| `abaplint.jsonc`, `.github/abaplint/` | ABAP Standard (v750), ABAP Cloud, 7.02 |
| `abap2ui5lint.jsonc` | The abap2UI5 linter over `src/01` |
| `.github/scripts/rename.mjs` | The namespace rename (`npm run rename`) - the same file in every addon, never edited here (see "Namespace rename") |
| `.github/workflows/` | `ci.yaml`, `ci-702.yaml`, `bump-deps.yaml`, `build-rename.yaml` (callers of the shared CI template), `check-addin.yaml`, `test-e2e.yaml` (see "Gates") |

## Rules for the host page (`webapp/`)

These break silently - in Excel, where no test of ours runs. `test/bsp.test.mjs`
holds most of them; keep it in step.

- **Office.js in the head, from Microsoft's CDN, before UI5**:
  `history_cache.js`, then
  `https://officeapis.public.onecdn.static.microsoft/1/office.js`, then
  `office_init.js`, then the UI5 bootstrap. Office.js must be in the top
  document and initialized before the body; it nulls
  `history.pushState`/`replaceState`, which the two files keep and restore
  (Microsoft's documented workaround). `office_init.js` calls
  `Office.onReady( )` at once - some hosts show no task pane until it is
  called.
- **No inline script, no inline handler, no `eval`.** The page must run under
  a Content-Security-Policy without `'unsafe-inline'`; the smoke test serves
  it with the README's policy and fails on a CSP violation.
- **`data-sap-ui-frameOptions="allow"`.** Excel on the web frames the page;
  what may frame it is the server's `frame-ancestors`, not UI5's.
- **UI5 1.71 is the floor** (abap2UI5's and the embed control's): no module,
  API or browser feature newer than what UI5 1.71 and the Office webviews
  (WebView2, WKWebView) have. The smoke test runs on 1.71 and 1.136.
- **Same origin.** The page starts the app through the embed control with a
  path on its own origin; never accept a URL from outside for the endpoint or
  for a script. The `app` parameter is checked against an ABAP class name
  before anything starts.
- **The logon is `logon.js`'s, and the same in embed-teams.** The host page
  asks the service for a session before the app starts (a `HEAD`, redirect
  manual); only a clear "logon" answer (401, a redirect, an HTML page) shows
  *Sign in* - anything else starts the app, so the desktop and a system the
  probe misreads still run. The dialog opens **in the click** (a later one
  is blocked), the Storage Access API is asked only in a frame and only
  after the dialog. The logon page is a path on this origin (`logon.path`),
  never a URL from outside; `auth.html` loads Office.js like the host page
  and reports to the task pane only what it probed itself. A change to
  `logon.js` or `test/logon.test.mjs` goes into both repositories.
- **The page decides nothing about the app.** It picks the class, hands over
  the URL parameters and `office_host` / `office_platform`, and shows one
  plain-DOM message line (textContent only) when Office or the app is not
  there. Everything else is the ABAP app's.
- **Page names: letters, digits, `_`, `.` and `/` only.** A hyphen makes
  `CL_O2_API_PAGES=>CREATE_NEW_PAGE` fail with `invalid_name`, and abapGit
  then refuses the whole BSP; `build-bsp.mjs` refuses such a file.
- **Long lines break the BSP.** A source line over 255 characters is refused
  by `build-bsp.mjs` (the system keeps pages as 255-character rows).
- After any change to `webapp/` or a bump of `@abap2ui5/embed-control`:
  `npm run bsp` and commit `src/02` with it.

## Rules for the BSP (`src/02`)

- **Generated, never edited.** `npm run bsp:check` (CI) fails on any
  difference. The format is abapGit's serialization - the one abap2UI5's
  `tools/app2bsp` writes: pages padded to 255 characters, LF, no final
  newline, XML with a UTF-8 BOM, ICF file names `<name padded to 15><first 25
  hex of sha1(URL)>.sicf.xml`.
- **Text pages only.** abapGit's WAPA serializer stores pages as text, so no
  image or other binary goes into `webapp/` - the icons are served elsewhere
  (`--icons`).
- **The BSP's identity is `Z2UI5_XL`** (BSP, ICF nodes, the default `--path`
  of the manifest, `BSP_PATH` of the test server). Renaming it touches all
  of them and the README. The namespace rename leaves it alone for that
  reason (see "Namespace rename").
- `/sap/bc/ui5_ui5/sap/z2ui5_xl/resources/` is the system's UI5 - the page
  bootstraps from `resources/sap-ui-core.js`, and the embed control lives
  under `thirdparty/`, never under `resources/`.

## Rules for the demo app (`src/01`)

- Built like any abap2UI5 app (abap2UI5 `docs/agents/building-apps.md`):
  `z2ui5_cl_ui5_view_builder` in the house chain layout (`npm run fmt:chains`),
  one IF chain of lifecycle checks, `follow_up_action( )` with
  `cs_event-control_by_id` for `write` / `read`.
- **Narrow width.** The task pane is about 350 px wide: no `OverflowToolbar`
  for the main actions (they vanish into the overflow menu), popin columns
  for the tables.
- Lint-clean for ABAP Standard, ABAP Cloud and the 7.02 downport, and for the
  abap2UI5 linter at `failOn: warning`. Class names `^Z2UI5_CL_XL_`, within
  25 characters (the budget of abap2UI5's namespace rename).
- **No literal names a `z2ui5_` object.** The rename rewrites references,
  never a literal; `npm run rename` fails on one. Derive the name from a
  typed reference instead.
- The view declares the control's namespace itself
  (`xmlns:z2ui5_cci` = `z2ui5_cci.cc`, the prefix of custom-controls'
  `z2ui5_cl_cci=>c_ns`) and emits it with `tag( ns = 'z2ui5_cci' )`, so the
  demo has no ABAP dependency on custom-controls - only one at run time.
  The abap2UI5 linter knows the control's attributes only for the former
  `z2ui5.cc.ExcelBridge` (`lib/cc-controls.mjs` of abap2UI5/linter);
  whatever it finds, fix rather than waive.
- An enum-typed property never gets an initial value from a binding
  (`MessageStrip type` = `""` terminates the app) - seed it in `model_init`.

## Rules for the manifest

- **Add-in only manifest (XML).** It installs on every Excel platform; the
  unified manifest does not install on perpetual Office for Windows. A JSON
  variant would be an addition, never a replacement.
- The element order is the schema's (Microsoft: *manifest element ordering*);
  `test/manifest.test.mjs` checks it - a new element goes into its place and
  into the test.
- Every URL is https; the id is derived from host, path and app unless given,
  so writing a manifest again replaces the installed add-in.
- The permission stays `ReadWriteDocument`; the ExcelApi requirement is the
  newest API set the bridge uses (1.4 today) - raise it when the control
  starts to use something newer.

## Gates

```bash
npm ci
npm run check        # lint, format:check, test, bsp:check, abaplint, abaplint:cloud, check:abap2ui5, rename
npm run e2e:build && npm run e2e
```

| Workflow (`name:`) | Does |
|---|---|
| `ci.yaml` (`ci`) | the ABAP part, from the shared CI template of abap2UI5-addons ([rap-runtime](https://github.com/abap2UI5-addons/rap-runtime/blob/main/.github/ci/README.md), pinned by commit, moved by `bump-deps`): abaplint Standard and Cloud, `npm run check:702` (a scratch copy downported and linted, `.github/scripts/check-702.sh`), the abap2UI5 linter (render off), the namespace rename (`npm run rename`) - jobs `check / abaplint (./abaplint.jsonc)`, `check / abaplint (.github/abaplint/abap_cloud.jsonc)`, `check / npm run check:702`, `check / abap2ui5lint`, `check / rename` |
| `build-rename.yaml` (`build-rename`) | template, manual: `rename.mjs --name <name>` and a push of the result to the branch `rename_<name>` - never commit to such a branch by hand |
| `check-addin.yaml` (`check-addin`) | ESLint, Prettier, `npm test`, `bsp:check`; a generated manifest through Microsoft's validation service |
| `ci-702.yaml` (`ci-702`) | template: on every push to `main` `npm run auto_downport` writes the downported `702` branch, then the same run lints it - never commit to `702` by hand |
| `test-e2e.yaml` (`test-e2e`) | The Playwright smoke test, UI5 1.136 and 1.71 |

ci, check-addin and test-e2e run on pull requests, pushes to `main` and weekly (the lint
configs follow abap2UI5 `main` and `702`).

`npm run check` leaves out, as CONVENTIONS §3 asks to name:

- **the 7.02 lint** - `npm run check:702` (a scratch copy in `build/702`,
  about three minutes);
- **the online manifest validation** - it posts the manifest to Microsoft's
  service (`office-addin-manifest validate`); `npm test` checks the manifest
  offline;
- **the e2e test** - it needs a Chromium and the transpiled backend
  (`npm run e2e:build`, which fetches open-abap-core).

Pins, named as CONVENTIONS §4 asks: `@abap2ui5/node-runtime` and
`@abaplint/transpiler-cli` move together (the transpiler must be the version
the runtime's `package.json` names; `build-backend.mjs` refuses others);
`@openui5/sap.m` 1.136 and `ui5-1.71-sap.m` (an npm alias of
`@openui5/sap.m@1.71`) are the two UI5 versions of the smoke test;
`@abap2ui5/embed-control` is exact, because its copy is committed in `src/02`;
custom-controls is a commit (`CUSTOM_CONTROLS_COMMIT` in
`test/e2e/build-backend.mjs`), fetched by `npm run e2e:build` and never
committed.

**What the gates cannot prove**: that a real Excel loads the add-in, the real
Office.js under the page's CSP, logon and cookies in Excel on the web, that a
`rename_<name>` branch imports and runs on a renamed abap2UI5. The
README's "What is tested" lists it; keep that list honest when something
gets verified by hand.

## Namespace rename

`npm run rename` (CI: `check / rename`, the last step of `npm run check`) and
the manual `build-rename` workflow are abap2UI5's namespace rename -
`.github/scripts/rename.mjs`, the same file in every repository that has one
(byte for byte: it is left out of ESLint and Prettier here; a change goes to
all of them). Every `z2ui5_` object becomes `<name>_...` (a customer name such
as `ZMYUI5`) or `/<ns>/...` (a registered namespace), and so does every
reference to abap2UI5, which is cloned and renamed along: the branch
`rename_<name>` runs on an abap2UI5 renamed with the same name by its own
`build-rename`. Without `--name` the check takes the worst case, a
10-character name. Not complete, and `package.json` `config` says where -
every run prints it:

- **`src/01` is renamed**: `Z2UI5_CL_XL_DEMO` -> `ZMYUI5_CL_XL_DEMO` /
  `/CA2UI5/CL_XL_DEMO`, with its references to `z2ui5_if_app`,
  `z2ui5_if_client`, `z2ui5_cl_ui5_view_builder`. The UI5 namespace in its
  view (`xmlns:z2ui5_cci` = `z2ui5_cci.cc`, the control
  `z2ui5_cci.cc.ExcelBridge`) is a frontend module id, not an ABAP object,
  and stays - custom-controls' own rename keeps its resource root
  `z2ui5_cci` too.
- **`src/02` is not renamed and not in the branch** (`renameSkip`). abaplint
  renames a BSP since 2.120.121 and `rename.mjs` hands it over - without the
  skip `Z2UI5_XL`, its pages and its two ICF nodes all get the new name. What
  no rename changes is what the pages say: `host.js` starts
  `Z2UI5_CL_XL_DEMO` on `/sap/bc/z2ui5` when its URL names no `app` or
  `endpoint`, `auth.js` asks the same service. A renamed copy would start the
  original's app. Do not take `src/02` out of `renameSkip` before the pages
  derive both from their own address; then the README and the comments in
  `ci.yaml` and `build-rename.yaml` have to follow. `build-bsp.mjs`,
  `bsp:check` and the manifest's default `--path` do not: they work on
  `main`, which keeps its names.
- **Nothing outside `src/` is renamed**, and nothing has to be while the BSP
  keeps its name: `webapp/`, `scripts/manifest.mjs`, the tests and the
  workflows name `z2ui5_xl` and the defaults `Z2UI5_CL_XL_DEMO` and
  `/sap/bc/z2ui5`, all of the unrenamed installation. A renamed one is reached
  through the same host page with its URL parameters:
  `npm run manifest -- --app ZMYUI5_CL_XL_DEMO --endpoint /sap/bc/zmyui5`
  (the host page and the generator accept a namespaced class name). So the
  BSP comes from `main`; a system that has only renamed installations still
  pulls `main` for it, demo class `Z2UI5_CL_XL_DEMO` included, which does not
  activate there without an unrenamed abap2UI5.
- A change that spans several repositories: `RENAME_DEPS_FROM=<dir> npm run
  rename` takes abap2UI5 from the clone in `<dir>`.

## Conventions

- All text files are LF-only (`.gitattributes`); JavaScript, JSON and CSS are
  formatted with Prettier (`.prettierrc`); Markdown is not.
- Node 22 (`.nvmrc`), scripts are ESM `.mjs` in `scripts/`.
- Actions are pinned to a commit SHA with the version in a trailing comment;
  `bump-deps.yaml` moves them, with the npm dependencies, once a month in one
  pull request. Workflows ask for `contents: read` only - except that one,
  which needs to push its branch and open the pull request, and the callers
  of the template's `ci` (its badge job, which never runs here) and `ci-702`
  (the push to `702`), which grant `contents: write` to the called workflow;
  every job that runs pull request code keeps a read-only token.
- `changelog.txt`: `unreleased` on top, one line per user-visible change.
- The ecosystem-wide rules live in abap2UI5's
  [CONVENTIONS.md](https://github.com/abap2UI5/abap2UI5/blob/main/.github/shared/CONVENTIONS.md).
