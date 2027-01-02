# VSTO-to-Office.js feature inventory and parity matrix

## Scope and status

This inventory was derived from the existing `CS\ExcelScriptTools.csproj`, all 38 C# source files in the project, `Ribbon.xml`, `ThisAddIn.cs`, application settings, bundled JSON data, and the existing MSTest project. The existing VSTO project remains the behavior reference and has not been changed.

Status meanings:

- **Implemented, host verification pending**: present in the web project and compiles; not yet verified in Excel desktop or Excel on the web.
- **Not started**: behavior exists in VSTO but has not been ported.
- **Alternative required**: no direct Office.js/browser equivalent; use the proposed alternative or document an intentional retirement.

No item is marked as fully parity-tested. Keep this file updated as each behavior is migrated and compared with the VSTO add-in.

## Existing VSTO component inventory

| Area | Existing components | Responsibility and migration notes |
|---|---|---|
| Add-in lifecycle | `ThisAddIn.cs`, `ThisAddIn.Designer.cs` | Captures the Excel application, subscribes to application-level sheet-selection changes, invalidates Ribbon state, and unsubscribes on shutdown. Office.js has workbook/worksheet events only where the relevant ExcelApi set is supported; the web add-in has no VSTO startup/shutdown lifecycle. |
| Ribbon | `Scripts\Ribbon.cs`, `Ribbon.xml` | Builds the custom Script Tools tab, groups, native controls, custom buttons, menus, edit/combo boxes, contextual menu, Backstage tab, dynamic labels/images/enabled/visible state, and callbacks. A web add-in uses the manifest command surface and a task pane; Backstage and arbitrary context-menu UI are not equivalent. |
| Startup data/configuration | `Scripts\Data.cs`, `Scripts\JsonTableData.cs`, `Properties\Settings.settings`, `Properties\Settings.Designer.cs` | Loads/creates per-user JSON files, configures local paths and Windows ACLs, supplies alias/date/time/graph lookup data, and saves user changes. Web alternative: packaged/read-only defaults and workbook-scoped Office settings or browser storage for non-sensitive preferences; centralized shared data would require a secured API. Windows ACL behavior cannot be reproduced in Office.js. |
| Script/business logic | `Scripts\ScriptGenerationHelpers.cs`, `Scripts\DialectScriptGenerators.cs`, `Scripts\Formula\DaxFormula.cs`, `DqlFormula.cs`, `MarkupFormula.cs`, `PlSqlFormula.cs`, `TSqlFormula.cs` | Produces generated formulas/text from the current selection/table and user options. These algorithms are migration priorities; port pure rules to tested TypeScript or extract a compatible shared .NET library only after behavior and framework compatibility are assessed. |
| Syntax highlighting | `Scripts\Syntax\CaseInsensitivePatternDefinition.cs`, `ColorUtils.cs`, `Expression.cs`, `ExpressionType.cs`, `PatternDefinition.cs`, `PatternStyleMap.cs`, `StringExtensions.cs`, `StyleGroupPair.cs`, `SyntaxHighlighter.cs`, `SyntaxStyle.cs`, `TextBoxBaseExtensions.cs` | Highlights script text in a WinForms text control. Browser alternative: a React editor/viewer with equivalent syntax/color rules; no parity implementation yet. |
| Excel panes/forms | `TaskPane\WorksheetList.cs` and designer; `Script.cs` and designer; `TableData.cs` and designer; `GraphData.cs` and designer; `Settings.cs` and designer | Worksheet navigation/visibility/order; script viewing/editing; table data and lookup lists; graph-data UI; user configuration. Web task panes/dialogs must be rebuilt as HTML/React, not WinForms. Only the worksheet-list slice is implemented so far. |
| Error handling/logging | `Scripts\ErrorHandler.cs`, `log4net` configuration, `Scripts\AssemblyInfo.cs` | Logs detailed errors and user/machine/workbook metadata to a local file, displays WinForms messages, and checks workbook/selection/table/edit-mode preconditions. Web alternative: explicit task-pane errors and privacy-conscious browser/remote diagnostics; no local machine/user data collection. |
| Assembly/deployment/Windows integration | `Scripts\AssemblyInfo.cs`, `ExcelScriptTools.csproj`, `app.config`, ClickOnce settings | Reads assembly metadata, opens local/deployment paths, writes uninstall/registry metadata, and supports ClickOnce install/update. Office web add-ins use hosted web assets and manifest deployment; registry writes, ClickOnce, and arbitrary local paths have no direct web equivalent. |
| Tests | `CS.Tests\ScriptGenerationHelpersTests.cs`, `CS.Tests\ScriptHelp.Tests.csproj` | Existing MSTest coverage for C# helpers. Keep these tests intact; add web unit tests for ported pure rules and Excel-host integration tests for Office.js calls. |

### Existing Ribbon and command inventory

- **Clipboard**: native Paste/Cut/Copy controls and **Copy Visible**, which copies only visible cells from a selection.
- **Sheet Options**: native Calculate Now and Show Formulas controls; **Worksheet List** task pane.
- **Format Data Table**: Format As Table control/gallery, Freeze Panes gallery, Remove Duplicates; Separate Values and a configurable delimiter; Clean Data (remove nonprintable characters and trim); Update Blanks/zero-string replacement; Clear Interior Color; selected/all date formatting; time formatting; table alias/date/time format selectors and list dialogs; Add Script Formula menu.
- **Formula menu (22 actions)**: DQL Append, Append/Locked, Create, Truncate/Append, Update, Update/Locked; T-SQL Create Table, Insert Values, Merge Values, Select Values, Select Union, Update Values; PL/SQL equivalents of those six; Markdown Table, HTML Table, XML Values; DAX Data Table. The context menu repeats applicable cleaning, formatting, and formula actions.
- **Help and About**: How To (GitHub README), Report Issue (GitHub issue creation), Settings; add-in name/version/release/copyright and a graph-data command.
- **Backstage custom UI**: a Script Tools page toggles visibility for T-SQL, PL/SQL, DQL, and code formula groups. Office add-in commands do not provide a direct equivalent to this VSTO Backstage extension.
- **Task panes**: Worksheet List, Script, Table Data, Graph Data, and Settings.

### Business and configuration details

- The workbook-oriented data includes `App_Data\TableAlias.json`, `DateFormat.json`, `TimeFormat.json`, `GraphData.json`, and `GraphDataResults.json`. These are local per-user JSON files in the VSTO deployment, not a database.
- VSTO application defaults include table alias `tbl`, script column `SCRIPT`, null text `NULL`, quote `'`, date format `dd-mmm-yyyy`, time format `h:mm:ss AM/PM`, separate-value delimiter `;`, table style `TableStyleMedium15`, and formula-group visibility flags. Preserve and test these defaults during migration.
- The VSTO project targets .NET Framework 4.8 and references Excel/Office interop, VSTO tools, Windows Forms, `System.Drawing`, `System.Windows.Forms.DataVisualization`, and `log4net` 3.6.0 plus .NET support packages. The web add-in currently needs none of these C# dependencies.
- No database connection or authenticated third-party API was found in the inspected project. Remote GitHub links for help/issues and ClickOnce deployment metadata are present; these are not workbook-data APIs.
- VSTO also uses Windows clipboard access, local file operations, filesystem ACL/security APIs, registry access, process/Office integration, and COM object lifetime management. Browser/Office.js permissions and sandboxing are materially different; do not treat these as transparent ports.

## Feature parity matrix

| Feature | VSTO source and behavior | Web implementation / proposed approach | Office.js support and limitations | Status |
|---|---|---|---|---|
| Add-in startup and Ribbon invalidation | `ThisAddIn_Startup`, `ThisAddIn_Shutdown`, `SheetSelectionChange` | Office.js initialization through `Office.onReady`; add narrowly scoped workbook events as supported and remove handlers on pane teardown. | Office.js has event APIs, but not VSTO application lifecycle events; event availability is requirement-set and client dependent. | Not started (Office initialization exists). |
| Script Tools Ribbon tab | `Ribbon.xml` custom Script Tools tab and multiple groups | XML manifest exposes a Script Tools custom tab with an Open Script Tools task-pane command. Expand with supported add-in command buttons. | Add-in commands support task panes and supported buttons/menus; not every VSTO control, dynamic callback, native control, Backstage item, or contextual surface can be recreated. | Partial: one task-pane command. |
| Worksheet list and refresh | `TaskPane\WorksheetList.cs` | List all worksheets, show active/visibility state, refresh, and activate a selected worksheet. | `worksheets` collection, `getActiveWorksheet`, `activate`; ExcelApi 1.1. Workbook host interaction must be tested. | Implemented, host verification pending. |
| Worksheet visibility | `WorksheetList.cs` supports Visible, Hidden, Very Hidden | Fluent UI selector sets all three states and surfaces host errors. | Read is ExcelApi 1.1; write is ExcelApi 1.2. Hiding the final visible sheet or an unsupported host state may fail in Excel and is reported. | Implemented, host verification pending. |
| Alphabetical sheet ordering | `WorksheetList.cs` ascending/descending sort | Sort names and update worksheet positions using Excel.js. | Worksheet position is available in ExcelApi 1.1. Confirm that batch position updates match VSTO ordering for mixed-case/localized names in Excel. | Implemented, host verification pending. |
| Script formula generation | `DialectScriptGenerators.cs`, `Formula\*.cs`, helper classes; 22 actions listed above | Script tab exposes all 22 DQL, T-SQL, PL/SQL, markup, and DAX generators. It reads the active table's values and shows copyable script output in the pane without modifying workbook cells. The table alias is configurable and validated; update/merge generators require the user to supply a WHERE key or replace a TODO match-key placeholder. | These generators produce script text rather than VSTO's generated Excel formula column; dialect semantics, date handling, filtered rows, and parity still need validation in Excel. | Partial: all generator options are available; formula-column write-back and VSTO parity are not implemented. |
| Script/table task pane | `TaskPane\Script.cs`, `TableData.cs` | React task-pane/editor and table tools, preserving user input, validation, and selection behavior. | Task panes and range/table APIs are supported; WinForms controls and modal interactions are not. | Not started. |
| Data cleaning | `Ribbon.cs` `CleanData`; Ribbon and context-menu commands | Data Tools cleans and trims text in the active table's data rows, skips formulas, and colors changed cells sky blue. | Range values/formulas are batched; Excel's prefix apostrophe metadata is not exposed in the same way as VSTO. | Implemented, host verification pending. |
| Blank/zero replacement | `ZeroStringToNull` and configurable replacement | Data Tools replaces truly blank cells in the active table's data rows; the default replacement is `NULL`. | Formulas and numeric zero values are preserved; the default is not yet persisted as a user preference. | Implemented, host verification pending. |
| Split/separate delimited values | `SeparateValues`, configurable delimiter | Data Tools splits the selected table column and inserts rows with the remaining row values copied. | Inserted rows copy evaluated values, not formulas; table filters or protected sheets may prevent row insertion and surface a host error. | Implemented, host verification pending. |
| Date and time formatting | `FormatDateColumns`, `FormatDateColumnsAll`, `FormatTimeColumns`; JSON format lists | Data Tools applies editable number formats to the selected table column or all detected date columns. | ExcelApi returns date serials as numbers; all-date detection uses number-format patterns or parseable text and cannot infer an unformatted serial date. Formats currently reset to defaults each pane load. | Implemented, host verification pending. |
| Table styling and duplicate removal | Native Format As Table / Remove Duplicates Ribbon controls and custom table commands | Data Tools removes duplicate rows from the active table using every column; table styling remains a future migration. | Remove Duplicates requires ExcelApi 1.9 and removes rows only when all table-column values match. | Partial: duplicate removal implemented, table styling not started. |
| Clear cell fill and native sheet options | `ClearInteriorColor`; native Calculate Now, Show Formulas, Freeze Panes | Data Tools clears fill from the active table's data and header rows; the worksheet view also exposes Calculate Now and a Show Formulas toggle. | Formula display uses the desktop-only ExcelApiDesktop 1.1 window API; Freeze Panes remains available through Excel's native controls. | Partial: table fill clearing and Calculate Now implemented; Show Formulas is desktop-only; Freeze Panes not started. |
| Table aliases and date/time lookup lists | `Data.GetTable`, JSON files, Ribbon combo boxes, alias/date/time dialogs | Port lookup data and editing screens; use workbook settings or browser storage for non-sensitive user preferences. | Office.js does not expose arbitrary local files or VSTO user settings. Workbook settings are workbook-scoped and are not secret storage. | Not started. |
| Graph data pane | `TaskPane\GraphData.cs`, graph JSON, chart-related Ribbon command | Rebuild React UI; use Excel.js chart APIs for workbook charts and decide whether graph JSON remains bundled or moves to a secured service. | Chart APIs exist, but exact generated graph/UI behavior must be examined and tested before claiming parity. | Not started. |
| Settings and formula-group visibility | `TaskPane\Settings.cs`, `Properties\Settings.settings`, Backstage checkboxes | Help tab exposes DQL, T-SQL, PL/SQL, and Code toggles; disabled groups are excluded from the Code generator dropdown, and preferences persist in browser local storage. | Browser local storage is scoped to the browser profile and does not sync across devices like a centralized user profile. | Partial: script-type visibility toggles implemented; other VSTO settings are not migrated. |
| Syntax highlighting | `Syntax\*.cs` and WinForms script text controls | Port tokenization/colors into a React script view/editor with unit tests. | Browser-rendered text is supported; WinForms extension hooks are not. | Not started. |
| Copy visible cells | `Ribbon.cs` `CopyVisibleCells` | Read visible/selected cells and offer a user-initiated clipboard copy or an in-workbook copy action. | Office.js can read ranges; browser clipboard APIs are HTTPS/user-gesture/host-policy constrained and do not equal arbitrary Windows clipboard access. | Alternative required; not started. |
| Help, issue reporting, and About | `OpenReadMe`, `OpenNewIssue`, Ribbon labels and metadata | Help tab provides links to the repository README and GitHub issue form, plus add-in name, version, release date, and copyright metadata. | Metadata is compiled from the manifest and existing application release setting; the copyright year follows the current year. | Partial: Help links and add-in metadata implemented; no separate About panel. |
| Logging and errors | `ErrorHandler`, log4net local file, Windows username/machine/workbook path in logs, WinForms alerts | Surface actionable errors in task-pane UI; add privacy-reviewed telemetry only if needed, excluding workbook contents and host identity by default. | Browser sandbox cannot write the VSTO log path or read machine/user identity in the same way. | Partial: task-pane errors are shown; structured logging is not implemented. |
| User JSON files and ACLs | `Data.Initialize`, `SetUserPath`, filesystem operations and ACL setup | Bundle immutable defaults, use supported Office/browser storage for preferences, or introduce an authenticated API for centrally managed data. | Arbitrary local file access, Windows identity, and ACL changes are not available to a web add-in. | Alternative required; not started. |
| Registry and ClickOnce | `AssemblyInfo` registry writes, VSTO project ClickOnce/update configuration | Deploy web assets and add-in manifest through an approved web host and Microsoft 365 admin/sideload process. | Registry, ClickOnce, and VSTO installation behavior cannot be reproduced by Office.js. | Alternative required. |
| External services/authentication | GitHub help/issue URLs and deployment metadata; no database or authenticated API found | Keep GitHub links as external links. Add Entra ID/API auth only if a future server-side capability requires it. | No secrets or API tokens belong in frontend code; current add-in has no backend or authentication requirement. | Links not migrated; no API required currently. |
| Windows/other Office integration | Windows Forms, COM interop, filesystem, clipboard, registry, process/deployment APIs | Replace only where a supported browser/Office API exists; otherwise document a manual or backend alternative. | No general COM, Windows-only API, process launch, Snipping Tool, or cross-application Office automation in Office.js. | Alternative required. |

## Excel host verification checklist

Run this checklist in both Excel desktop and Excel on the web before marking an Office.js feature as host-verified. Run the web steps in a supported Microsoft 365 tenant with the development server reachable over HTTPS. Record failures rather than treating a successful build or manifest validation as host verification.

### Test setup and result record

1. Record the date, tester, Excel client (desktop/web), Excel version/build or web channel, operating system/browser, and add-in commit or build under test.
2. Follow the corresponding sideload instructions in the README and confirm the task pane opens without an error MessageBar or browser console exception.
3. Make a fresh copy of a test workbook for each host run. Create three worksheets named `Alpha`, `bravo`, and `Charlie`; keep all three visible initially.
4. On `Alpha`, create an Excel table named `HostTest` with these columns and sample rows:

   | ID | Name | where ID | Split | Date | Time | Formula | Blank |
   |---:|---|---:|---|---|---|---|---|
   | 1 | `  Ada` followed by a trailing space | 1 | `red;blue` | 2027-01-02 | 08:15:00 | `=1+1` | *(leave empty)* |
   | 2 | `O'Reilly` | 2 | `green` | 2027-02-03 | 16:30:00 | `=2+2` | 0 |
   | 2 | `O'Reilly` | 2 | `green` | 2027-02-03 | 16:30:00 | `=2+2` | 0 |

   Apply date number format `dd-mmm-yyyy` to Date and time format `hh:mm` to Time. Include a string containing a leading/trailing space and a nonprinting character in a disposable copy when checking Clean Data. Save a pristine copy; several checks intentionally mutate the workbook.
5. For each case below, restore the pristine copy or recreate the affected table before continuing. Record **Pass**, **Fail**, **Blocked**, or **Not supported**, and include the observed result/error. Do not mark unsupported host behavior as a pass.

### Worksheet management (desktop and web)

- [ ] Manage lists all three sheets, identifies `Alpha` as active, and shows each visibility state correctly; Refresh reflects a name or visibility change made in Excel.
- [ ] Activate `bravo`; Excel makes it active and the task pane updates the active marker after refresh/action completion.
- [ ] Set `Charlie` to Hidden, then Very Hidden, then Visible. Each selection is reflected in Excel and after Refresh.
- [ ] Sort A-Z and Z-A; verify visible sheet order is alphabetical in each direction, including the mixed-case name. Confirm the action is disabled when any sheet is not visible.
- [ ] Attempt to hide the last visible worksheet in a disposable workbook. Excel must retain its required visible sheet and the task pane must surface any host error without claiming success.

### Table operations (desktop and web)

- [ ] Clean Data trims leading/trailing whitespace and removes nonprinting characters from text data rows, leaves formulas unchanged, and reports the changed-cell count. Check the changed-cell fill color if it is part of the current implementation.
- [ ] Update Blanks replaces genuinely empty data cells with `NULL` (or the entered replacement); numeric zero and formula cells remain unchanged.
- [ ] Separate Values with delimiter `;` splits `red;blue` into two table rows, preserves the other row values as implemented, and reports the number of added rows.
- [ ] Format Date and Format Time apply a chosen listed or custom number format to the selected table column. Reopen the pane and check whether formats reset, as currently documented.
- [ ] Remove Duplicates removes only the duplicate row whose values match across every table column; verify distinct rows remain.
- [ ] Calculate Now recalculates formulas and updates their displayed results.
- [ ] Clear Interior Color removes fill from the table header and data rows without changing values or number formats.
- [ ] Repeat relevant operations with a formula-containing table, an empty table, filtered rows, and a protected worksheet. Confirm formulas/zero values are preserved where expected and any unsupported operation produces a visible error.

### Script generation (desktop and web)

- [ ] Enable DQL, T-SQL, PL/SQL, and Markup in Help > Settings so all 22 options are available; verify each toggle immediately filters the Script dropdown and persists after closing/reopening the pane.
- [ ] Select a cell inside `HostTest`, generate each option, and confirm output appears in the pane without adding or changing workbook cells. Verify no-table selection and empty-table cases show an actionable error.
- [ ] Enter alias `host_test`; confirm DQL, SQL, and DAX outputs use it. Try blank, whitespace, punctuation, and SQL-injection-like aliases; generation must be blocked with a validation message. Check SQL create-table output uses the alias for both CREATE and generated INSERT statements.
- [ ] Check SQL/DQL output for quoted strings, apostrophes, booleans, blanks, and numeric values; check date values are emitted as ISO dates/timestamps without changing ordinary numbers.
- [ ] Check DAX output infers date, integer, decimal, boolean, and string columns and emits the expected `DATATABLE` values.
- [ ] Check Markdown escaping, HTML entity escaping, and XML tag/value escaping. Confirm generated output is copyable and clipboard permission failures are surfaced.
- [ ] Repeat with a date-formatted numeric cell, an ordinary numeric cell, a formula column, and a hidden/filtered row; record any difference from expected table contents and from VSTO behavior.

### Desktop-only and release checks

- [ ] In Excel desktop, verify Show Formulas toggles on and off. Confirm the control is unavailable in Excel on the web and that the rest of the pane remains usable.
- [ ] Verify Ribbon rendering, task-pane open/close/reopen, and add-in sideload/uninstall in each host.
- [ ] Compare behavior with the VSTO reference for each feature being promoted to parity-tested. Update the feature matrix only after both host runs pass; include host/build details and link the issue for any blocked or failing case.
- [ ] Automated checks pass: `npm run validate`, `npm run lint`, `npm test`, and `npm run build:dev`. These checks do not replace the live-host steps above.

### Host run record

| Date | Tester | Host/version | Browser/OS | Commit/build | Result or issue |
|---|---|---|---|---|---|
| | | Excel desktop | | | |
| | | Excel on the web | | | |
