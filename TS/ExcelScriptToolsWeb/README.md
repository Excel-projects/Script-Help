# Excel Script Tools Web Add-in

`ExcelScriptToolsWeb` is the modern Office.js migration project for the existing Script Tools Excel VSTO add-in. It is developed alongside the .NET Framework 4.8 VSTO project; the VSTO project and the repository-root README are intentionally unchanged.

This is an incremental migration, not a feature-complete replacement. The current web add-in includes worksheet management, table data cleaning/formatting, and 22 script-generation options. Formula options render copyable script text from the active table; they do not write generated formulas into workbook cells. Date-formatted cells are generated as ISO 8601 values in SQL, DQL, and markup outputs, and as DAX `DATETIME` values. The feature inventory, compatibility decisions, and remaining work are tracked in [FEATURE-PARITY.md](FEATURE-PARITY.md).

## Architecture

- `manifest.xml` is the Excel add-in-only XML manifest. It declares a Script Tools custom Ribbon tab and opens the React task pane.
- `src/taskpane/components/App.tsx` contains worksheet management, data-tool, and script-generation UI, built with React and Fluent UI.
- `src/taskpane/taskpane.ts` contains worksheet/table operations and reads the active table for script generation through the Excel JavaScript API.
- `webpack.config.js` builds the task pane and copies manifest/assets. HTTPS is used for local development. A production build requires an explicit HTTPS hosting URL.
- No API/backend is included: the current features operate directly on the workbook. Add a C# API or shared .NET library only if later migrations require capabilities that cannot safely or practically run in Office.js.

The Office.js requirement set in the manifest is ExcelApi 1.9. Listing, activation, worksheet position, and visibility use earlier ExcelApi versions; the data tools use active-cell table lookup available by ExcelApi 1.9. The supported Office hosts and versions must be confirmed against Microsoft's requirement-set availability and tested in each target Excel client before release.

## Requirements

- Node.js 24 or later and npm. Use a currently supported Node.js LTS release.
- Visual Studio 2026 with the JavaScript project workload/SDK for loading `ExcelScriptToolsWeb.esproj`.
- Excel desktop for the integrated local debugging command. Excel on the web can be tested by sideloading the XML manifest while the local HTTPS server is reachable.
- A trusted Office add-in development certificate. The Office add-in debugging tools provision/manage the local certificate.

## Install and validate

From `TS\ExcelScriptToolsWeb`:

```powershell
npm install
npm run validate
npm run lint
npm test
npm run build:dev
```

`npm run validate` checks the XML manifest. `npm run lint` checks the TypeScript/React project. `npm test` runs the Node.js built-in tests for script generation and Excel value formatting. `npm run build:dev` compiles a local development bundle. The **Excel Script Tools Web CI** workflow runs these checks after `npm ci` on every pull request.

## Run and debug

### Excel desktop

```powershell
npm start
```

The Office add-in debugging tool starts the HTTPS dev server and sideloads `manifest.xml` into Excel. In Visual Studio, open `TS\ExcelScriptToolsWeb\ExcelScriptToolsWeb.slnx`, select `ExcelScriptToolsWeb` as the startup project, and start debugging. `ExcelScriptToolsWeb.esproj` uses the same npm start command and a development build command.

Stop the sideloaded add-in with:

```powershell
npm stop
```

### Excel on the web

1. Start the HTTPS server with `npm run dev-server`.
2. In Excel on the web, use **Home > Add-ins > More Add-ins > Upload My Add-in** and select `manifest.xml` (the exact menu labels can vary by tenant).
3. Keep the local server running and ensure the browser can trust/reach the development HTTPS endpoint. Use a supported Microsoft 365 test tenant.
4. Remove the sideloaded add-in in Excel when finished.

The web-host sideload flow and worksheet/data operations have not yet been exercised in a live Excel host in this repository. Use the repeatable desktop and web host verification runbook in [FEATURE-PARITY.md](FEATURE-PARITY.md) to record results before claiming host verification.

## Build and deployment

For a production bundle, set the HTTPS base URL where the built files will be hosted, then run:

```powershell
$env:EXCELTOOLS_WEB_PRODUCTION_URL = "https://your-host.example/"
npm run build
```

The build replaces the local development origin in the copied manifest. It fails if the variable is missing or does not use HTTPS; no fictitious production URL is embedded. To prepare and validate a release, run the **Excel Script Tools Web release validation** workflow from GitHub Actions and provide the production asset base URL. It builds and validates `dist/manifest.xml`, uploads the production bundle as an artifact, and checks that the manifest's hosted URLs and required task-pane assets are reachable at the supplied URL. The workflow does not publish files to a hosting provider; for a new release, deploy the artifact using your approved hosting process and run the workflow again to verify the deployed files. Tenant deployment, production icons, and privacy/support pages remain release tasks.

## Security and data handling

- The manifest requests `ReadWriteDocument` because the add-in changes worksheet visibility/position and table cell contents/formatting.
- The web add-in does not contain credentials, access tokens, an API, or an external workbook-data upload path.
- Office.js calls are scoped to the active workbook and failures are shown in the task pane rather than silently ignored.
- Workbook content should not be sent to a future service unless that service has an explicit data-minimization, authentication, authorization, and privacy design.
- Do not store secrets in workbook settings or browser storage. Configure Entra ID/MSAL only if a future authenticated API is actually required.

## Dependency advisories

Checked 2027-01-02: `npm audit --omit=dev` reports zero vulnerabilities. The full audit still reports 9 advisories (2 moderate, 7 high) in transitive Office development/sideload tooling dependencies. A non-forced `npm audit fix` did not update those dependencies, so no overrides or forced upgrades were applied. `webpack-dev-server` was updated from 6.4.1 to 6.5.0 within its existing major version; lint, tests, manifest validation, and the development build pass. These advisories affect local development tooling, not the production add-in bundle. Recheck for upstream fixes before release or toolchain upgrades.

## Migration and known limitations

- The old VSTO UI, formula generators, table styling, lookup/configuration screens, logging, ClickOnce publishing, and Windows integrations have not all been migrated. Table duplicate removal and calculation are implemented; Show Formulas is supported only in Excel desktop. The parity matrix marks each feature's state and proposed alternative.
- Office.js runs in a sandboxed web runtime and cannot use Excel COM, VSTO custom task panes, WinForms, the Windows registry, arbitrary local files, ACL APIs, or ClickOnce. Use Office.js, browser UI/storage, a secured backend, or an explicitly documented manual alternative where possible.
- Add-in commands and task panes do not reproduce Excel Backstage custom UI or arbitrary right-click context-menu commands exactly. Recreate those operations as custom Ribbon commands/task-pane actions or use supported built-in Excel commands.
- Excel JavaScript API support varies by requirement set, Excel client, and update channel. Guard future optional APIs with `Office.context.requirements.isSetSupported` and update the manifest's minimum only when required.
- Full VSTO parity is not claimed until each migration is implemented and compared against the existing add-in in Excel desktop and Excel on the web.

## Outstanding implementation work

See [FEATURE-PARITY.md](FEATURE-PARITY.md) for the full inventory. The next migration slices are the script-generation engine and settings/lookup data, followed by table styling, the script/data/graph panes, help/about commands, event parity, and platform-specific alternatives. Add automated unit tests alongside each portable business-rule migration and host integration tests for Office.js behavior.
