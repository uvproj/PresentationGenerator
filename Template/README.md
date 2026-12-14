# Template

> Binary input assets (a PowerPoint template and an Excel chart workbook) used by PresentationGenerator when it produces `.pptx` reports.

## Agent Navigation

For repository-wide rules and task routing, start with
[`.github/AGENTS.md`](../.github/AGENTS.md).

For changes in this area:

- Read this README before modifying files here.
- Follow the local boundaries and conventions below.
- Run the validation commands listed in this document.

## Table of Contents

- [Purpose](#purpose)
- [Contents](#contents)
- [Overview](#overview)
- [Usage](#usage)
- [Examples](#examples)
- [Dependencies](#dependencies)
- [Architecture](#architecture)
- [Development Guidelines](#development-guidelines)
- [Common Patterns](#common-patterns)
- [Troubleshooting](#troubleshooting)
- [Related Documentation](#related-documentation)
- [Quick Reference](#quick-reference)
- [Contributing](#contributing)
- [Changelog](#changelog)

## Purpose

This folder holds the non-code inputs of the report generator:

- `SharePoint Report.pptx` is the slide template. The application copies it and edits the copy.
- `Charts.xlsx` is a workbook whose chart is injected into a slide of the copied report.

There is no source code here. The code that reads these files lives in the repository root (`Form1.cs`, `PresentationXMLHelper.cs`). The meaning of the name "SharePoint Report" beyond the file name is not documented in the repository.

## Contents

### File Structure

```mermaid
flowchart LR
    root["📁 Template/"]:::root
    root --> pptx["📊 SharePoint Report.pptx<br>Slide template (17 slides, binary)"]:::file
    root --> xlsx["📈 Charts.xlsx<br>Chart workbook (5 worksheets, binary)"]:::file
    root --> readme["📘 README.md<br>This file"]:::doc

    classDef root fill:#e8f4f8,stroke:#5a9ab0,color:#000000
    classDef file fill:#fff8e8,stroke:#b8a050,color:#000000
    classDef doc  fill:#f8e8f8,stroke:#a060a0,color:#000000
```

### Key Files

| File | Purpose | Notes |
|------|---------|-------|
| `SharePoint Report.pptx` | Report template copied by `Form1.btnGenerateReport_Click` | `None` item in `PresentationGenerator.csproj` (not copied to the output); contains 17 slides and 14 chart parts |
| `Charts.xlsx` | Source of the replacement chart passed to `PresentationXMLHelper.ReplaceChart` | `None` item in `PresentationGenerator.csproj` (not copied to the output); referenced by a hard-coded absolute path in `Form1.cs` |

## Overview

### What's Inside

- **`SharePoint Report.pptx`** - Template whose slides are addressed by zero-based index. `Form1.cs` currently edits slides 0, 2, 3, 5 and 8.
- **`Charts.xlsx`** - Worksheets: `Data Modified`, `Permission Inheritance`, `Application Complexity`, `Application Scale Scenarios`, `Sheet3`. Only `Application Complexity` is used by the current code.

### Organization Pattern

- Flat folder with two files; no subfolders.
- Both files are Office Open XML packages (ZIP archives), so they are binary in git and cannot be merged or reviewed as text.
- Dependency direction: application code reads these files; these files do not reference code.

## Usage

### When to Add Files Here

Add files here when they are input assets for report generation, for example another `.pptx` template or an `.xlsx` workbook that supplies charts.

### When NOT to Add Files Here

Avoid adding:

- C# source or designer files (they belong in the repository root).
- Generated reports. The application writes `Report_<timestamp>.pptx` into the output folder the user selects in the UI, not here.
- Assembly metadata or settings (see `../Properties/`).

### Naming Conventions

Existing files use title-style names with spaces and no version suffix (`SharePoint Report.pptx`, `Charts.xlsx`). Keep that style, and quote paths that contain spaces.

## Examples

Slide-to-code mapping as it exists in `Form1.cs` today (zero-based indexes):

| Slide index | Operation in code |
|---|---|
| 0 | `SubstituteText` replaces the `INVENTORYDATE` placeholder with the current date |
| 2 | `SubstituteText` fills values in order |
| 3 | `InsertDataIntoTable`, then `ReplaceChart(<path to Charts.xlsx>, "Application Complexity")` |
| 5 | `DeleteSlide` |
| 8 | `InsertDataIntoTable` with a users table |

Inspect the packages without Office installed:

```bash
unzip -l Template/Charts.xlsx
unzip -l "Template/SharePoint Report.pptx"
```

## Dependencies

- Read by `Form1.cs` and `PresentationXMLHelper.cs` through the Open XML SDK (`DocumentFormat.OpenXml` 3.5.1, NuGet).
- The template path is chosen in the UI and stored in the user setting `TemplatePath` (`../Properties/Settings.settings`; saved values live in the per-user .NET `user.config`).
- `Charts.xlsx` is not configurable; `Form1.cs` hard-codes `D:\Workbench\ShortThings\PresentationGenerator\PresentationGenerator\Template\Charts.xlsx`.

## Architecture

```mermaid
flowchart LR
    ui["Form1.cs"] -->|File.Copy| copy["Report_timestamp.pptx"]
    tpl["SharePoint Report.pptx"] -->|source of copy| copy
    ui --> helper["PresentationXMLHelper.cs"]
    helper -->|edits| copy
    xlsx["Charts.xlsx"] -->|chart FeedData| helper
```

## Development Guidelines

- Treat both files as binary. Do not edit them with text tools; use Microsoft Office or a compatible editor.
- Slides are addressed by index, so reordering, adding or removing slides in the template shifts the indexes used in `Form1.cs`. Update `Form1.cs` in the same change.
- Renaming or removing the `Application Complexity` worksheet breaks `ReplaceChart`, which looks up the worksheet by name (case-insensitive).
- `ReplaceChart` requires the target slide to contain at least one chart part.
- Keep placeholder text such as `INVENTORYDATE` in sync with the strings passed to `SubstituteText`.
- `../PresentationGenerator.Tests/` runs tests against temporary copies of both files (`dotnet test PresentationGenerator.Tests` from the repository root); run it after any change here. Then validate by building the project per the root `../README.md` (`dotnet build PresentationGenerator.csproj`, Windows with the .NET 10 SDK; add `-p:EnableWindowsTargeting=true` on Linux) and generating a report manually.
- Known issue: `ReplaceChart` fails for every worksheet except the first (`Data Modified`), because it uses the workbook's sheet relationship id (`rId3` for `Application Complexity`) to look up the chart in the drawing part (`rId1`). It is covered by a skipped test.

## Common Patterns

- Copy-then-edit: the template is never modified in place; a timestamped copy is.
- Replace-by-lookup: worksheets are located by name, slides by index.

## Troubleshooting

| Symptom | Likely cause |
|---|---|
| "Template file does not exist" | The path in the Template text box is wrong or empty |
| "Unable to get chart object in current slide." | The slide at the current index has no chart part |
| "Unable to get worksheet ... in the workbook." | Worksheet name not found in `Charts.xlsx` |
| `ArgumentOutOfRangeException` from `ReplaceChart` for `Application Complexity` | Known `ReplaceChart` issue described in Development Guidelines |
| File-not-found for `Charts.xlsx` | The hard-coded `D:\Workbench\...` path in `Form1.cs` does not exist on this machine |

## Related Documentation

- [`../README.md`](../README.md) - Project overview, build and usage
- [`../CONTRIBUTING.md`](../CONTRIBUTING.md) - Contribution guidance
- [`../Properties/README.md`](../Properties/README.md) - User settings (`TemplatePath`, `OutputFolderPath`)
- [`../PresentationGenerator.Tests/README.md`](../PresentationGenerator.Tests/README.md) - Automated tests that use these files

## Quick Reference

| Need | Where |
|---|---|
| Change which slides are edited | `../Form1.cs` (`btnGenerateReport_Click`) |
| Change slide/table/chart editing logic | `../PresentationXMLHelper.cs` (tests in `../PresentationGenerator.Tests/`) |
| Change the default template path | `../Properties/Settings.settings` |
| List package contents | `unzip -l <file>` |

## Contributing

See [`../CONTRIBUTING.md`](../CONTRIBUTING.md). When committing changes to these binary files, describe in the commit message what changed in the slides or worksheets, since the diff cannot show it.

## Changelog

No changelog is kept for this folder. Use `git log -- Template` for history.
