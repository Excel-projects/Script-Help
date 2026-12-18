<img align="left" src="../Images/ReadMe/header.png">

<br>

<details>
  <summary><b>Table of Contents</b></summary>

- <a href="#title">About</a>
- <a href="#dependencies">Dependencies</a>
- <a href="#building">Building</a>
- <a href="#running-locally">Running Locally</a>
- <a href="#functionality">Functionality</a>
  - <a href="#right-click-menu">Right Click Menu</a>
  - <a href="#key-tips">Key Tips</a>
  - <a href="#sheet-options">Sheet Options</a>
  - <a href="#clipboard-group">Clipboard</a>
  - <a href="#format-data-table-group">Format Data Table</a>
    - <a href="#format-all-dates">Format All Dates</a>
  - <a href="#add-script-formula-menu-buttons-ribbon-menu">Add Script Formula</a>
  - <a href="#help-group">Help</a>
- <a href="#configuration">Configuration</a>
  - <a href="#application-settings">Application settings</a>
  - <a href="#local-json-data">Local JSON data</a>
  - <a href="#logging">Logging</a>
- <a href="#publishing-and-deployment">Publishing and Deployment</a>
  - <a href="#publish-in-visual-studio">Publish in Visual Studio</a>
  - <a href="#clickonce-updates">ClickOnce updates</a>
- <a href="#troubleshooting">Troubleshooting</a>
- <a href="#source-layout">Source Layout</a>
- <a href="#glossary-of-terms">Glossary of Terms</a>
</details>

<a id="user-content-title" class="anchor" href="#title" aria-hidden="true"> </a>
## About
  
This Add-In is used for cleaning & creating a script for batch loading records into SQL Server, Oracle, Documentum, Markup, Markdown or DAX. The functionality within the ribbon allows a quick way of preparing a bulk data load. Otherwise, the requests can be both time-consuming and error prone. It is written as a VSTO Add-In in C#. 

<h1 align="left">
  <img src="../Images/ReadMe/excel.ribbon.gif" />
</h1>

<br>


<a id="user-content-dependencies" class="anchor" href="#dependencies" aria-hidden="true"> </a>
## Dependencies
<br>

|Software                                   |Dependency                 |Project                    |
|:------------------------------------------|:--------------------------|:--------------------------|
|[Microsoft Visual Studio](https://www.visualstudio.com/vs/whatsnew/)|Solution|VSTO|
|[Microsoft Office Developer Tools](https://visualstudio.microsoft.com/vs/features/office-tools/)|Solution|VSTO|
|[Microsoft Excel](https://www.microsoft.com/en-au/software-download/office)|Project|VBA, VSTO|
|[Extensible Markup Language (XML)](https://www.rondebruin.nl/win/s2/win001.htm)|Ribbon|VBA, VSTO|
|[Log4Net](https://www.nuget.org/packages/log4net/) |Error Logging |VSTO|
|[ScreenToGif](http://www.screentogif.com/)|Read Me|VBA, VSTO|
|[Snagit](http://discover.techsmith.com/snagit-non-brand-desktop/?gclid=CNzQiOTO09UCFVoFKgod9EIB3g)|Read Me|VBA, VSTO|
|Badges ([Library](https://shields.io/), [Custom](https://rozaxe.github.io/factory/), [Star/Fork](http://githubbadges.com))|Read Me|VBA, VSTO|
<br>

<a id="user-content-install" class="anchor" href="#install" aria-hidden="true"> </a>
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

<a id="user-content-functionality" class="anchor" href="#functionality" aria-hidden="true"> </a>
## Functionality 
This Excel ribbon is inserted after the “Home” tab when Excel opens. Listed below is the detailed functionality of this application and its components.  

<a id="user-content-rightclick" class="anchor" href="#rightclick" aria-hidden="true"> </a>
### Right Click Menu 
This custom context menu is only available inside an Excel table. [shortcut menu](https://github.com/Excel-projects/Script-Help/blob/master/CS/Ribbon.xml#L676-L859)

<h1 align="left">
  <img src="../Images/ReadMe/ribbon.rightclick.bmp" />
</h1>

<a id="user-content-keytips" class="anchor" href="#keytips" aria-hidden="true"> </a>
###	Key Tips
KeyTips are keyboard shortcuts for Ribbon controls. Press ALT to display them, then type the displayed key sequence to activate a control. Script Help defines KeyTips for its C# VSTO Ribbon; Office may assign a different sequence if one conflicts with a built-in control or another add-in.

<a id="user-content-sheet-options" class="anchor" href="#sheet-options" aria-hidden="true"> </a>
### Sheet Options (Group)

- **Calculate Now** recalculates the workbook.
- **Show Formulas** toggles the display of formulas in worksheet cells.
- **Worksheet List** opens a task pane for viewing or changing worksheet visibility.

<a id="user-content-clipboard" class="anchor" href="#clipboard" aria-hidden="true"> </a>
###	Clipboard (Group)

<a id="user-content-paste" class="anchor" href="#paste" aria-hidden="true"> </a>
#### Paste (Menu)
* Paste the contents of the clipboard

#### Copy (Button)
* Copies the selection on to the clipboard so you can paste it somewhere else

<a id="user-content-copy-visible-cells" class="anchor" href="#copy-visible-cells" aria-hidden="true"> </a>
#### Copy Visible ([Button](https://github.com/Excel-projects/Script-Help/blob/master/CS/Scripts/Ribbon.cs#L691-L714))
* Copies only the visible cells from a selection

<a id="user-content-format-data-table" class="anchor" href="#format-data-table" aria-hidden="true"> </a>
### Format Data Table (Group)

These buttons have the following constraints: 
* Only runs on visible columns. Column hiding can be used to control which columns are included in the script formula. 
* Attempt to automatically determine data type of column (text, numeric, date) in order to apply correct quoting and formatting. 
* For numeric columns if a specific number format has been applied to the entire column then this will be used when formatting the data. This can be used to control the specific data load format of a numeric column if needed. 

<a id="user-content-format-as-table" class="anchor" href="#format-as-table" aria-hidden="true"> </a>
#### Format as Table (Button)
* Quickly format a range of cells and convert it to a Table by choosing a Table Style. 

<a id="user-content-freeze-panes" class="anchor" href="#freeze-panes" aria-hidden="true"> </a>
#### Freeze Panes (Button)
* Keep a portion of the sheet visible while the rest of the sheet scrolls

<a id="user-content-remove-duplicates" class="anchor" href="#remove-duplicates" aria-hidden="true"> </a>
#### Remove Duplicates (Button)
* Delete duplicate rows from a sheet

<a id="user-content-separate-values" class="anchor" href="#separate-values" aria-hidden="true"> </a>
#### Separate Values ([Button](https://github.com/Excel-projects/Script-Help/blob/master/CS/Scripts/Ribbon.cs#L1155-L1192))
* Separate values into new rows from the selected column by a delimited string value setting

<a id="user-content-clean-data" class="anchor" href="#clean-data" aria-hidden="true"> </a>
#### Clean Data ([Button](https://github.com/Excel-projects/Script-Help/blob/master/CS/Scripts/Ribbon.cs#L715-L872))
* This feature runs through all the data in the table and removes unprintable characters and trims leading and trailing spaces. 
* The number of cells cleaned is shown in a message box and cleaned cells are highlighted. 

<a id="user-content-update-blanks" class="anchor" href="#update-blanks" aria-hidden="true"> </a>
#### Update Blanks (Button)
* Replaces blank cells in the active table with the configured replacement text, highlights the changed cells, and reports the number updated. Set the replacement text in the adjacent field.

<a id="user-content-clear-interior-color" class="anchor" href="#clear-interior-color" aria-hidden="true"> </a>
#### Clear Interior Color ([Button](https://github.com/Excel-projects/Script-Help/blob/master/CS/Scripts/Ribbon.cs#L1076-L1154))
* Clears the interior color of cells in a named range or data table.

<a id="user-content-table-alias" class="anchor" href="#table-alias" aria-hidden="true"> </a>
#### Table Alias ([Dropdown](https://github.com/Excel-projects/Script-Help/blob/master/CS/Scripts/Data.cs#L49-L62))
* Changes the prefix to the header and footer line script column
* These values can be updated using the build button “…” to the right of the dropdown

<a id="user-content-format-date-columns" class="anchor" href="#format-date-columns" aria-hidden="true"> </a>
#### Format Date ([Button](https://github.com/Excel-projects/Script-Help/blob/master/CS/Scripts/Ribbon.cs#L873-L927))
* This feature applies the selected format from the dropdown e.g. "dd-mmm-yyyy" to all date columns it detects in the active table.  If there are zero strings in the column instead of “NULL”s, then the column is treated as a string.
* When data is cut and pasted from SSMS into Excel, for whatever reason, Excel chooses to format the dates with the (useless) format "mm:ss.0". This seems to be impossible to configure. 

<a id="user-content-format-all-dates" class="anchor" href="#format-all-dates" aria-hidden="true"> </a>
#### Format All Dates (Menu Button)
* Applies the selected date format to all date columns in the active table that contain dates without the configured null text.

<a id="user-content-date-find-format" class="anchor" href="#date-find-format" aria-hidden="true"> </a>
#### Format Date ([Dropdown](https://github.com/Excel-projects/Script-Help/blob/master/CS/Scripts/Ribbon.cs#L656-L666))
* This is the format the script looks for to finds dates
* These values can be updated using the build button “…” to the right of the “Date Format” dropdown

#### Format Time ([Button](https://github.com/Excel-projects/Script-Help/blob/master/CS/Scripts/Ribbon.cs#L984-L1075))
* This feature applies the selected format from the dropdown e.g. "hh:mm" to selected column from the active cell.

<a id="user-content-date-replace-format" class="anchor" href="#date-replace-format" aria-hidden="true"> </a>
#### Format Time ([Dropdown](https://github.com/Excel-projects/Script-Help/blob/master/CS/Scripts/Ribbon.cs#L656-L666))
* This is the date format the script uses to replace the formatting for date columns. 
* It defaults to ‘dd-mmm-yyyy’, and can be changed by the dropdown value or free text
* These values can be updated using the build button “…” to the right of the dropdown

<a id="user-content-add-script-column" class="anchor" href="#add-script-column" aria-hidden="true"> </a>
#### Add Script Formula (Menu Buttons) [ribbon menu](https://github.com/Excel-projects/Script-Help/blob/master/CS/Ribbon.xml#L307-L516)

<a id="user-content-menu-tsql" class="anchor" href="#menu-tsql" aria-hidden="true"> </a>
<kbd><a href="#menu-tsql" target="_blank"><img src="Resources/ScriptTypeTSql.png" width="16" height="16" title="T-SQL (Transact-Structured Query Language)" /></a></kbd>
T-SQL (Transact-Structured Query Language)
  - [T-SQL Create Table](https://github.com/Excel-projects/Script-Help/blob/master/CS/Scripts/Formula/TSqlFormula.cs#L10-L115) - This menu item will format the script column to drop/create the table then insert the values
  - [T-SQL Insert Values](https://github.com/Excel-projects/Script-Help/blob/master/CS/Scripts/Formula/TSqlFormula.cs#L116-L213) – This menu item will format the script column to use individual insert statements
  - [T-SQL Merge Values](https://github.com/Excel-projects/Script-Help/blob/master/CS/Scripts/Formula/TSqlFormula.cs#L214-L348) – This menu item will format the script column to use a merge statement with a select values
  - [T-SQL Select Values](https://github.com/Excel-projects/Script-Help/blob/master/CS/Scripts/Formula/TSqlFormula.cs#L449-L553) – This menu item will format the script column to be used in insert statements
  - [T-SQL Select Union](https://github.com/Excel-projects/Script-Help/blob/master/CS/Scripts/Formula/TSqlFormula.cs#L349-L448) – This menu item will format the script column to be used in an update statement
  - [T-SQL Update Values](https://github.com/Excel-projects/Script-Help/blob/master/CS/Scripts/Formula/TSqlFormula.cs#L554-L658) – This menu item will format the script column to use individual update statements

<a id="user-content-menu-plsql" class="anchor" href="#menu-plsql" aria-hidden="true"> </a>
<kbd><a href="#menu-plsql" target="_blank"><img src="Resources/ScriptTypePlSql.png" width="16" height="16" title="PL/SQL (Procedural Language/Structured Query Language)"/></a></kbd>
PL/SQL (Procedural Language/Structured Query Language)
  - [PL/SQL Create Table](https://github.com/Excel-projects/Script-Help/blob/master/CS/Scripts/Formula/PlSqlFormula.cs#L10-L118) - This menu item will format the script column to drop/create the table then insert the values
  - [PL/SQL Insert Values](https://github.com/Excel-projects/Script-Help/blob/master/CS/Scripts/Formula/PlSqlFormula.cs#L119-L216) – This menu item will format the script column to use individual insert statements
  - [PL/SQL Merge Values](https://github.com/Excel-projects/Script-Help/blob/master/CS/Scripts/Formula/PlSqlFormula.cs#L217-L341) - This menu item will format the script column to use a merge statement with a select values
  - [PL/SQL Select Values](https://github.com/Excel-projects/Script-Help/blob/master/CS/Scripts/Formula/PlSqlFormula.cs#L342-L446) - This menu item will format the script column to be used in insert statements
  - [PL/SQL Select Union](https://github.com/Excel-projects/Script-Help/blob/master/CS/Scripts/Formula/PlSqlFormula.cs#L447-L546) – This menu item will format the script column to be used in an update statement
  - [PL/SQL Update Values](https://github.com/Excel-projects/Script-Help/blob/master/CS/Scripts/Formula/PlSqlFormula.cs#L547-L660) – This menu item will format the script column to use individual update statements

<a id="user-content-menu-dql" class="anchor" href="#menu-dql" aria-hidden="true"> </a>
<kbd><a href="#menu-dql" target="_blank"><img src="Resources/ScriptTypeDql.png" width="16" height="16" title="DQL (Documentum Query Language)"/></a></kbd>
DQL (Documentum Query Language)
  - [DQL Append](https://github.com/Excel-projects/Script-Help/blob/master/CS/Scripts/Formula/DqlFormula.cs#L10-L153) – This menu item will format the script column to be used in an append statement for Documentum (this is used for repeating values)
  - [DQL Append/Locked](https://github.com/Excel-projects/Script-Help/blob/master/CS/Scripts/Formula/DqlFormula.cs#L154-L310) – This menu item will format the script column to be used in an append statement for Documentum (this is used for repeating values) and unlocks and then locks the record.
    - The table must contain a column header with 'WHERE'. 
    - Add “WHERE” before the column name in the header you want to use as criteria.
  - [DQL Create](https://github.com/Excel-projects/Script-Help/blob/master/CS/Scripts/Formula/DqlFormula.cs#L311-L426) – This menu item will format the script column to be used in an create statement for Documentum
  - [DQL Truncate/Append](https://github.com/Excel-projects/Script-Help/blob/master/CS/Scripts/Formula/DqlFormula.cs#L427-L571) – This menu item will format the script column to be used in an truncate and then append statement for Documentum (this is used for repeating values).
    * The table must contain a column header with 'WHERE'. 
    * Add “WHERE” before the column name in the header you want to use as criteria.
  - [DQL Update](https://github.com/Excel-projects/Script-Help/blob/master/CS/Scripts/Formula/DqlFormula.cs#L572-L711) – This menu item will format the script column to be used in an update statement for Documentum
  - [DQL Update/Locked](https://github.com/Excel-projects/Script-Help/blob/master/CS/Scripts/Formula/DqlFormula.cs#L712-L850) – This menu item will format the script column to be used in an update statement for Documentum and unlocks and then locks the record.
    - The table must contain a column header with 'WHERE'. 
    - Add “WHERE” before the column name in the header you want to use as criteria.

<a id="user-content-menu-github" class="anchor" href="#menu-github" aria-hidden="true"> </a>
<kbd><a href="#menu-github" target="_blank"><img src="Resources/ScriptTypeGitHub.png" width="16" height="16" title="GitHub Markdown"/></a></kbd>
Markdown Language
  - [Markdown table](https://github.com/Excel-projects/Script-Help/blob/master/CS/Scripts/Formula/MarkupFormula.cs#L10-L91) - creates a table format for Markdown Read Me documentation (e.g. GitHub)

<a id="user-content-menu-markup" class="anchor" href="#menu-markup" aria-hidden="true"> </a>
<kbd><a href="#menu-markup" target="_blank"><img src="Resources/ScriptTypeCode.png" width="16" height="16" title="Markup Language"/></a></kbd>
Markup Language
  - [HTML Table](https://github.com/Excel-projects/Script-Help/blob/master/CS/Scripts/Formula/MarkupFormula.cs#L92-L208) - creates a HTML table structure
  - [XML Values](https://github.com/Excel-projects/Script-Help/blob/master/CS/Scripts/Formula/MarkupFormula.cs#L209-L300) - creates XML structure

<a id="user-content-dax-datatable" class="anchor" href="#dax-datatable" aria-hidden="true"> </a>
#### DAX DATATABLE
* Generates a DAX `DATATABLE` expression from the active Excel table. It infers column types, includes only visible rows and columns, and displays the generated expression in the script pane. Empty cells and the configured null text become `BLANK()`.

<a id="user-content-help" class="anchor" href="#help" aria-hidden="true"> </a>
###	Help (Group)

<a id="user-content-how-to" class="anchor" href="#how-to" aria-hidden="true"> </a>
#### How To… (Button)
* Opens a webpage of the read me documentation

<a id="user-content-api-doc" class="anchor" href="#api-doc" aria-hidden="true"> </a>
#### Report Issue (Button)
* Opens a page to create a new issue for the product

<a id="user-content-settings" class="anchor" href="#settings" aria-hidden="true"> </a>
#### Add-In Settings (Button)

<kbd>
VSTO
<br>
  <img align="left" src="../Images/ReadMe/vsto.ribbon.settings.png" />
</kbd>

- Types of VSTO Settings
  - Application Settings
    - These settings can only be changed in the project and need to be redeployed
    - They will appear disabled in the form
  - User Settings
    - These settings can be changed by the end-user
    - They will appear enabled in the form

<a id="user-content-about" class="anchor" href="#about" aria-hidden="true"> </a>
###	About (Group)
<h1 align="left">
  <img src="../Images/ReadMe/ribbon.group.about.png" />
</h1>

<a id="user-content-description" class="anchor" href="#description" aria-hidden="true"> </a>
#### Add-in Name (Label)
* The application name with the version [<img src="../Images/ReadMe/ribbon.easteregg.ico">](https://raw.githubusercontent.com/Excel-projects/Script-Help/master/Images/ReadMe/ribbon.easteregg.gif "Easter Egg")

<a id="user-content-install-date" class="anchor" href="#install-date" aria-hidden="true"> </a>
#### Release Date (Label)
* The release date of the application

<a id="user-content-copyright" class="anchor" href="#copyright" aria-hidden="true"> </a>
#### Copyright (Label)
* The author’s name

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

## Troubleshooting

- **The add-in does not load:** confirm Office, VSTO runtime, trust, certificate, and ClickOnce installation settings.
- **JSON data is missing or invalid:** restore the default files under `App_Data` or delete/recreate the local data copy after preserving any required custom values.
- **The log file is not created:** verify that `App_PathLocalData` exists and that the current user can write to it.
- **A Ribbon command is disabled:** open a workbook and select a valid range or Excel table, and check the command prerequisites.
- **Publishing fails:** verify the UNC/network share, Office tools installation, signing certificate, and application version.

<br>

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

<a id="user-content-glossary-of-terms" class="anchor" href="#glossary-of-terms" aria-hidden="true"> </a>
## Glossary of Terms
<br>

| Term                      | Meaning                                                                                  |
|:--------------------------|:-----------------------------------------------------------------------------------------|
| COM |Component Object Model (COM) is a binary-interface standard for software components introduced by Microsoft in 1993. It is used to enable inter-process communication and dynamic object creation in a large range of programming languages. COM is the basis for several other Microsoft technologies and frameworks, including OLE, OLE Automation, ActiveX, COM+, DCOM, the Windows shell, DirectX, UMDF and Windows Runtime.  |
| DAX |Data Analysis Expressions (DAX) is a library of functions and operators that can be combined to build formulas and expressions in Power BI, Analysis Services, and Power Pivot in Excel. DAX formulas are very similar to Excel formulas.|
| DQL |DQL is used to query Documentum which is a content management system used to create, manage, deliver, and archive all types of content from text documents and spreadsheets to digital images, HTML, and XML components. DQL uses syntax that is a superset of ANSI-standard SQL (Structured Query Language) DQL statements operate on objects and sometimes on tables/rows but SQL statements operate only on tables/rows |
| HTML|Hypertext Markup Language is the standard markup language for creating web pages and web applications|
| PL/SQL |PL/SQL (Procedural Language/Structured Query Language) is Oracle Corporation's procedural extension for SQL and the Oracle relational database |
| T-SQL |Transact-SQL (T-SQL) is Microsoft's and Sybase's proprietary extension to SQL. SQL, the acronym for Structured Query Language | 
| UNION |The SQL UNION operator combines the result of two or more SELECT statements.|
| VSTO |Visual Studio Tools for Office (VSTO) is a set of development tools available in the form of a Visual Studio add-in (project templates) and a runtime that allows Microsoft Office 2003 and later versions of Office applications to host the .NET Framework Common Language Runtime (CLR) to expose their functionality via .NET.|
| XML|Extensible Markup Language (XML) is a markup language that defines a set of rules for encoding documents in a format that is both human-readable and machine-readable.The design goals of XML emphasize simplicity, generality, and usability across the Internet. It is a textual data format with strong support via Unicode for different human languages. Although the design of XML focuses on documents, the language is widely used for the representation of arbitrary data structures such as those used in web services.|
<br>

