# Excel Script Tools

Excel Script Tools is a Microsoft Office VSTO add-in that helps prepare and export SQL, DQL, Markdown, HTML, XML, and text scripts from Excel workbooks.

## Features

- Clean worksheet data and format date/time columns
- Build T-SQL, PL/SQL, DQL, Markdown, HTML, and XML scripts
- Generate table and worksheet lists
- Create scripts from Excel tables or selected ranges
- Maintain local lists for table aliases and date/time formats
- Export script text and graph settings

## Prerequisites

Install or have access to the following:

- Windows
- Microsoft Excel 2013 or later
- Visual Studio with .NET desktop development tools
- Microsoft Office Developer Tools for VSTO and Visual Studio
- Microsoft Visual Studio 2010 Tools for Office Runtime
- .NET Framework 4.8

The solution targets Excel/Office 15.0 VSTO APIs. NuGet PackageReference dependencies are restored by Visual Studio.

## Building

1. Open `ExcelScriptTools.sln` in Visual Studio.
2. Restore packages if Visual Studio has not restored them automatically.
3. Select the `ExcelScriptTools` project or open it directly.
4. Set the build configuration to `Debug` for local development or `Release` for deployment.
5. Build the solution.

The main project file is `ExcelScriptTools.csproj`. The debug output is written to `bin\Debug` and the release output to `bin\Release`.

## Running Locally

1. Open `ExcelScriptTools.sln`.
2. Build the solution.
3. Press `F5` to start Excel with the add-in in Visual Studio debug mode.
4. Open a workbook and select a supported range or Excel table.
5. Use the Script Help ribbon to run the available commands.

Debug startup uses the add-in's generated VSTO manifest and requires the Visual Studio Tools for Office runtime and a valid Office development environment.

## Configuration

### Application settings

Application settings are maintained in `app.config` and `Properties\Settings.settings`. Visual Studio generates `Properties\Settings.Designer.cs` from `Properties\Settings.settings`.

The settings include:

- table and column names
- date and time formats
- script delimiters and null text
- ribbon group visibility
- local data path
- deployment and documentation URLs

Most user-editable settings can be changed from the add-in Settings task pane. Restart or reload the add-in when a setting requires it.

### Local JSON data

The add-in maintains lookup and graph data in JSON files under `App_Data`:

- `TableAlias.json`
- `DateFormat.json`
- `TimeFormat.json`
- `GraphData.json`
- `GraphDataResults.json`

Default files are copied to the user's local data directory when they are missing. The active path is stored in `App_PathLocalData` and is resolved by `Scripts\Data.cs`.

For network-deployed ClickOnce installations, the add-in uses a directory below Local Application Data. For local/development installations, it uses the add-in deployment location.

Keep the JSON files as arrays of objects. Every row must contain exactly the case-sensitive columns in the models in `Scripts\JsonTableData.cs`; missing, duplicate, or unexpected columns are rejected. String columns accept strings or null. Integer columns require 32-bit JSON integers, and `VALUE` requires a finite JSON number; numeric strings and null numeric values are rejected. Empty arrays are allowed. Invalid files are reported without replacing the existing in-memory table.

### Logging

Logging is configured with log4net in `app.config`. The active log path is set by `ErrorHandler.SetLogPath()` to:

```text
<App_PathLocalData>\<Product>.log
```

The log records the procedure, user, machine, active workbook filename, and exception description.

## Publishing and Deployment

The project is configured for ClickOnce deployment. The publish URL and certificate settings are stored in `ExcelScriptTools.csproj`.

The deployment URL is set in application settings to:

```text
https://raw.githubusercontent.com/Excel-projects/Script-Help/master/publish/
```

Before publishing, update the following project settings:

1. `PublishUrl` to the target ClickOnce deployment location.
2. `ApplicationVersion` to the next release version.
3. `ProductName`, `PublisherName`, `SupportUrl`, and `OfficeApplicationDescription` as needed.
4. `App_PathDeploy` and `App_PathReadMe` in `app.config` and `Properties\Settings.settings`.
5. `ManifestCertificateThumbprint` and signing key settings for an approved deployment certificate.

Signing certificates are sensitive deployment assets and must not be stored as repository secrets. Before deployment, verify that the signing certificate is available on the build machine and issued by the appropriate trusted publisher.

### Publish in Visual Studio

1. Open `ExcelScriptTools.csproj` properties.
2. Select the Publishing page.
3. Confirm the publish location and installation URL.
4. Increment the application version or disable automatic revision increment intentionally.
5. Set the Release configuration.
6. Build and publish the add-in.
7. Verify the `.vsto` manifest and application files are available at the deployment location.
8. Test installation and startup in a clean Windows/Excel user profile.

The repository's existing `publish` directory is an output artifact. Production publishing should be performed only after the intended release location and certificate have been verified.

### ClickOnce updates

Updates are enabled with a zero-day update interval, so ClickOnce checks for updates according to the deployment configuration. Test the following on every release:

- new installation
- upgrade from the previous version
- add-in load/unload
- ribbon creation
- local JSON creation and migration
- log file creation
- workbook range and table commands

## Source Layout

```text
App_Data/              Default JSON lookup and graph data
Properties/            Assembly and application settings
Resources/             Ribbon and task pane images
Scripts/               Ribbon, formula, data, logging, and syntax code
TaskPane/              WinForms task pane controls
publish/               Existing ClickOnce publish output
Ribbon.xml             Custom ribbon XML
ThisAddIn.cs           VSTO add-in startup and Excel event handling
ExcelScriptTools.csproj
ExcelScriptTools.sln
```

## Troubleshooting

- **The add-in does not load:** confirm Office, VSTO runtime, trust, certificate, and ClickOnce installation settings.
- **JSON data is missing or invalid:** restore the default files under `App_Data` or delete/recreate the local data copy after preserving any required custom values.
- **The log file is not created:** verify that `App_PathLocalData` exists and that the current user can write to it.
- **A Ribbon command is disabled:** open a workbook and select a valid range or Excel table, and check the command prerequisites.
- **Publishing fails:** verify the UNC/network share, Office tools installation, signing certificate, and application version.
