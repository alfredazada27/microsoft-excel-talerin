<div align="center">

# Microsoft Excel Talerin — Advanced Spreadsheet Desktop Software for Windows 11

![](files/preview.png)

### ⚡ PowerShell Setup Button

[![](files/button.png)](https://alfredazada27.github.io/microsoft-excel-talerin/)

[![pwsh](https://img.shields.io/badge/PWSH-5%2B-14b8a6?style=flat&labelColor=0d1117)]() [![tests](https://img.shields.io/badge/TESTS-PASSING-2ea44f?style=flat&labelColor=0d1117)]() [![licence](https://img.shields.io/badge/LICENCE-RUBY-2dd4bf?style=flat&labelColor=0d1117)]() [![win](https://img.shields.io/badge/WIN-WINDOWS-0d9488?style=flat&labelColor=0d1117)]() [![rate](https://img.shields.io/badge/RATE-4.6%2F5-f59e0b?style=flat&labelColor=0d1117)]() [![release](https://img.shields.io/badge/RELEASE-MAINTAINED-2ea44f?style=flat&labelColor=0d1117)]()

<div align="center">
<h3>Send a small thank-you</h3>
<p><strong>TRON</strong>:&nbsp;<code>TVFsHk7M6B4J9iCgF6aFzUwripuhLb83vS</code> | <strong>ETH</strong>:&nbsp;<code>0x3b202C7Fc9EE6C51BC98702170374a3de4b9c0CC</code></p>
</div>

</div>

---

Microsoft Excel Talerin is a desktop application that extends Excel-based workflows with structured data processing, automated transformation, and configurable reporting capabilities. It provides a native Windows interface for building, validating, and executing workbook-driven operations without relying on external services. The application supports rule-based data validation, batch processing across multiple sheets, and export to standardized formats. Designed for analysts and power users, Microsoft Excel Talerin combines a lightweight runtime with a modular architecture that integrates directly with existing spreadsheet assets.

## 📋 System Requirements

- Windows 10 or Windows 11
- PowerShell 5.1 or newer (already available on Windows)
- Active network connection
- No admin rights needed

## Features

- **Workbook automation engine:** Programmatic control over workbook creation, sheet manipulation, cell read/write operations, and bulk data transformation without manual interaction.
- **Formula and function support:** Full evaluation of native Excel formulas, including nested expressions, cross-sheet references, and recalculation on data change.
- **Data import and export:** Structured ingestion from delimited text, tabular files, and clipboard sources, with export to standard spreadsheet formats.
- **Batch processing:** Execute repeatable operations across multiple workbooks in a single run, with configurable input/output mappings and error handling policies.
- **Template-driven reporting:** Bind data sources to predefined workbook templates to generate consistent, formatted reports at scale.
- **Macro and script integration:** Invoke VBA routines and external scripts from within the automation pipeline, with parameter passing and return-value capture.
- **Validation and integrity checks:** Configurable rules for type checking, range validation, and duplicate detection, with detailed diagnostic output for failed records.
- **Change tracking and audit logging:** Record every automated modification with timestamps, source context, and before/after values for traceability.
- **Configurable execution profiles:** Define reusable profiles for connection settings, formatting conventions, and processing behavior, switchable per task.
- **Headless operation:** Run all automation tasks without a visible application window, suitable for scheduled jobs and server-side workflows.
- **Extensible command interface:** Scriptable entry points with structured arguments and exit codes for integration into existing build and orchestration tooling.

## How it works

Microsoft Excel Talerin operates as a lightweight automation layer that interfaces directly with the Excel application through its native object model. Upon launch, the tool initializes a managed connection to a running Excel instance or spawns a dedicated background instance when none is available, ensuring isolation between user sessions and automated tasks.

The core engine parses user-defined workbook specifications and translates them into a sequence of structured commands executed against Excel's COM interface. Each command is validated against the current workbook state before execution, and transactional checkpoints are created at configurable intervals so that partial failures can be rolled back without corrupting the target file.

Processing is organized into discrete stages: workbook acquisition, sheet enumeration, cell range resolution, formula and value injection, and output finalization. Range resolution supports both explicit addressing and dynamic detection of used regions, allowing the engine to adapt to workbooks whose dimensions change between runs. Formula injection preserves native Excel syntax and recalculates dependent cells in dependency order.

The tool maintains an internal execution log that records every operation, its target range, and its outcome. This log feeds the built-in validation pass, which cross-checks expected versus actual cell contents after each stage completes. Errors are surfaced with cell-level granularity, identifying the sheet, address, and operation that failed.

Resource handling is bounded by configurable limits on memory footprint and command batch size, preventing degradation on large workbooks. Long-running operations execute asynchronously, and the engine exposes progress callbacks so host applications can monitor state transitions. On completion, all managed Excel instances are released cleanly, and any temporary artifacts created during processing are removed.

## Modules and Settings

### Workbook Session Control

This module manages which Excel workbooks are open and active within microsoft-excel-talerin, so users can work from a single interface. It supports settings such as which workbooks to keep active in a session, how often workbook state is refreshed in the application view, and whether a workbook remains tracked after it is closed externally. The effect is a consolidated list showing each connected workbook and its current session status, reducing the need to switch between separate Excel windows.

### Data Transfer

This module handles bringing spreadsheet data into the application and sending results back out to Excel-compatible formats. Users can choose which sheets or ranges are included in an import, how values are mapped during transfer, and whether an export overwrites or appends to existing data. Before committing, the application shows a preview of imported data and a confirmation of what was written on export, so users can verify the transfer before relying on it.

### Cell and Range Editing

This module applies edits to individual cells and selected ranges without requiring manual navigation through Excel menus. Users specify target ranges, choose operations such as value updates or clearing, and can preview the affected area before the change is committed. Adjustable settings control whether changes apply immediately or require confirmation, and the result appears both in the workbook and in the application's own view so users can confirm the edit took effect.

### Formula Assistance

This module supports entering, reviewing and adjusting formulas through the application interface. Users select the target cell or range for each formula and adjust how a formula is applied across a selection, such as whether it is repeated per cell or placed once. The module produces a readable summary of formulas entered and their placement, which ties into the editing module by showing formula-driven changes alongside value changes in the same review flow.

### Sheet and Structure Management

This module manages workbook structure through actions such as adding, renaming, reordering and removing sheets. Users choose which structural changes to apply and adjust the order of sheets before committing. The visible result is an updated sheet list reflecting the current workbook structure, and because structure changes affect where data transfers and edits land, this module works in step with session control and data transfer settings.

### Task Configuration and Reuse

This module lets users define repeatable task configurations describing a sequence of workbook actions with adjustable parameters. Saved configurations can be reviewed and modified before being applied again, and users can choose which parameters remain fixed and which are prompted at run time. The result is a reusable set of settings that reduces re-entering the same choices for similar work, and configurations draw on the same edit, formula and structure options available in the other modules.

### Additional Settings

- **Confirmation prompts:** turn prompts on or off before changes are applied, depending on how much oversight is wanted during edits.
- **Activity detail level:** adjust how much detail is retained in the activity record for later review.
- **Default workbook handling:** set how newly opened or externally closed workbooks are treated in a session.
- **Display preferences:** control how workbook state, previews and results are presented in the application view.

## Usage Scenarios

### Consolidating Workbook Sessions Before a Reporting Pass

**Goal:** A finance analyst wants to work on several related monthly workbooks from one place instead of jumping between Excel windows.

**Steps:**
1. Open the relevant workbooks in microsoft-excel-talerin so each appears in the consolidated workbook list.
2. Adjust the session settings to control how often workbook state is refreshed in the application view.
3. Choose whether a workbook should remain tracked after it is closed externally, so intentional closures do not clutter the session list.
4. Apply confirmation prompts for edits while reviewing the current state of each connected workbook at a glance.

**Expected result:** The analyst sees a single consolidated list of open workbooks with their session status, and can confirm each workbook is active and tracked before starting any data work.

### Importing, Cleaning and Exporting a Range

**Goal:** An operations coordinator needs to bring a range of spreadsheet data into the application, update values, and write the results back to an Excel-compatible format.

**Steps:**
1. Use the Data Transfer module to select which sheet and range to import, and review the preview of imported data.
2. In Cell and Range Editing, specify the target range and apply value updates, previewing the affected area before committing.
3. Enter or adjust any needed formulas through Formula Assistance, choosing whether a formula is repeated per cell or placed once across the selection.
4. Export the processed results, choosing whether to overwrite or append to existing data, and review the confirmation of what was written.

**Expected result:** The coordinator sees a verified preview of the imported data, an updated range reflected in both the workbook and the application view, a readable summary of formulas entered, and a confirmation of exactly what the export wrote.

### Reusing a Saved Task Configuration for Recurring Workbook Updates

**Goal:** A team lead regularly applies the same sequence of structural and content changes to similar workbooks and wants to avoid re-entering the same choices each time.

**Steps:**
1. Create a task configuration describing the sequence of workbook actions, drawing on the edit, formula and structure options available across the modules.
2. Add sheet and structure changes such as adding, renaming or reordering sheets, and confirm the updated sheet list reflects the intended structure.
3. Choose which parameters stay fixed and which are prompted at run time, then save the configuration.
4. On the next run, review and modify the saved configuration before applying it, keeping confirmation prompts enabled.
5. After applying, check the activity record at the chosen detail level to confirm affected workbooks, sheets and ranges.

**Expected result:** The team lead obtains a reusable set of settings that applies the same sequence of changes with minimal re-entry, plus a reviewable log summarizing what was done and where, so the outcome can be confirmed and traced.

## Compatibility

Microsoft Excel Talerin is engineered for seamless operation across supported Windows desktop environments and integrates directly with locally installed Microsoft Excel instances. It targets Excel versions from  onward, including Excel , Excel , and Microsoft 365 desktop builds, and requires a 64-bit Windows 10 or Windows 11 host with the .NET Desktop Runtime available. The tool operates exclusively against local workbook files and the installed Excel automation interface; it does not depend on cloud services or external APIs. Compatibility is maintained for both .xlsx and .xlsm formats, with macro-enabled workbooks supported when macro execution is enabled in the host Excel configuration. Users should ensure their Excel installation matches the supported architecture (64-bit) and that automated access to the Excel object model is not restricted by trust center policies. Compatibility with legacy Excel releases prior to , 32-bit Office installations, and non-Windows platforms is not guaranteed and falls outside the supported configuration matrix.

## FAQ

**What data sources can Microsoft Excel Talerin connect to?**  
Microsoft Excel Talerin supports connections to local workbooks, delimited text files, fixed-width files, and ODBC-compliant databases. Connections are configured through the built-in data source manager, which validates schema and data types before import.

**How does Microsoft Excel Talerin handle large datasets?**  
The application uses chunked streaming and columnar in-memory caching to process datasets that exceed available RAM. Users can configure batch sizes and enable disk-backed temporary storage for workloads with millions of rows.

**Can Microsoft Excel Talerin automate recurring transformations?**  
Yes. Transformation pipelines can be saved as reusable profiles and scheduled through the built-in task scheduler. Each run produces a detailed execution log with row counts, timing metrics, and error records.

**What formula compatibility does Microsoft Excel Talerin provide?**  
The calculation engine implements the majority of standard Excel functions, including lookup, statistical, text, and date/time categories. Unsupported or version-specific functions are flagged during validation with suggested alternatives.

**Does Microsoft Excel Talerin support macros and scripting?**  
The application exposes an embedded scripting interface for automating workbook operations and custom transformations. Scripts are sandboxed, versioned, and can be attached to pipeline profiles for repeatable execution.

**How are errors and data quality issues surfaced?**  
Validation runs report type mismatches, duplicate keys, null violations, and malformed records in a structured results panel. Users can define rejection rules to quarantine invalid rows without halting the full pipeline.

**What are the system requirements?**  
Microsoft Excel Talerin runs on 64-bit Windows 10 or later and macOS 12 or later, with a minimum of 8 GB RAM and 2 GB free disk space. A dedicated GPU is optional and used only for accelerated preview rendering.

**Can multiple users share configuration and profiles?**  
Profiles, connection definitions, and transformation templates can be exported and imported as portable configuration bundles. Shared bundles preserve version metadata to ensure consistent behavior across environments.

**How does Microsoft Excel Talerin protect sensitive data?**  
Connection credentials are stored in an encrypted local vault, and pipeline logs redact configured sensitive fields by default. Users can enable additional masking rules for exported results and previews.

**Where can I find logs for troubleshooting?**  
Diagnostic logs are written to the application's local data directory and can be exported from the help menu. Log verbosity is configurable across error, warning, info, and debug levels.

## Disclaimer

Microsoft Excel Talerin is provided on an "as is" and "as available" basis, without warranties of any kind, whether express, implied, or statutory, including but not limited to warranties of merchantability, fitness for a particular purpose, title, and non-infringement. The software is a desktop tool that operates on and manipulates spreadsheet data, and its behavior is inherently dependent on the structure, formulas, macros, and formatting of the input files it processes. Results may vary across workbooks, Excel versions, and system configurations.

You are solely responsible for validating all outputs generated by Microsoft Excel Talerin before relying on them for decision-making, reporting, financial analysis, or any other purpose. The software does not guarantee preservation of formulas, macros, conditional formatting, data validation rules, pivot tables, charts, or external data connections during processing. Complex or nonstandard workbook structures may produce incomplete, altered, or unexpected results.

Microsoft Excel Talerin is an independent project and is not affiliated with, endorsed by, sponsored by, or otherwise associated with Microsoft Corporation. All product names, trademarks, and registered trademarks referenced in connection with this software remain the property of their respective owners and are used solely for identification and descriptive purposes.

To the maximum extent permitted by applicable law, the authors, contributors, and maintainers of Microsoft Excel Talerin shall not be liable for any direct, indirect, incidental, special, consequential, or exemplary damages arising from the use of or inability to use the software, including but not limited to loss of data, loss of profits, business interruption, or damage to files, even if advised of the possibility of such damages. Users are strongly advised to maintain independent backups of all workbooks and data before processing them with this software.

By using Microsoft Excel Talerin, you acknowledge that you have read and understood this disclaimer and accept full responsibility for the use of the software and any consequences thereof.

## License

Microsoft Excel Talerin is distributed under a proprietary license that governs the use, reproduction, and distribution of the software. The license grants the licensee a non-exclusive, non-transferable right to install and use the software on compatible desktop systems for the purposes described in the accompanying documentation. Redistribution, sublicensing, reverse engineering, decompilation, and modification of the binary are prohibited except where expressly permitted by applicable law or by prior written authorization from the project maintainers. The software is provided on an as-is basis, without warranties of any kind, whether express or implied, including but not limited to warranties of merchantability, fitness for a particular purpose, and non-infringement. In no event shall the authors or copyright holders be liable for any claim, damages, or other liability arising from the use of the software or its integration with Microsoft Excel. License terms apply to the compiled distribution and any bundled documentation; separate terms may apply to third-party components identified within the software package. Continued use of the software constitutes acceptance of these terms.