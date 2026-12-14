# PresentationGenerator

A Windows desktop (WinForms) application that generates `.pptx` reports from a PowerPoint template. It copies a template, then edits the copy with the Open XML SDK: substituting placeholder text, filling tables, replacing a chart from an Excel workbook, and deleting slides.

> **Current state:** SDK-style C# WinForms project targeting **`net10.0-windows`** (`x86`, `WinExe`). The application is Windows-only; the Open XML editing code has an automated xUnit test project (`PresentationGenerator.Tests`) that runs on Linux and Windows, while the UI is validated by a manual run. It builds with the .NET 10 SDK; running the upgraded application has not been verified. This README documents the project as it is today.

## Table of Contents

- [Overview](#overview)
- [Getting Started](#getting-started)
- [Usage](#usage)
- [Architecture](#architecture)
- [Project Structure](#project-structure)
- [Configuration](#configuration)
- [Template Placeholders](#template-placeholders)
- [Development](#development)
- [Known Limitations](#known-limitations)

## Overview

| Item | Value |
|---|---|
| Language | C# (default language version for .NET 10; `ImplicitUsings` and `Nullable` are disabled) |
| Target framework | `net10.0-windows` (`TargetFramework`; `UseWindowsForms` is `true`) |
| Application type | WinForms executable (`OutputType` `WinExe`, `PlatformTarget` `x86`) |
| Build system | .NET SDK (`dotnet build PresentationGenerator.csproj`; SDK-style project, no `.sln` file) |
| Package manager | NuGet (`PackageReference` in `PresentationGenerator.csproj`) |
| Tests | xUnit project `PresentationGenerator.Tests` (`net10.0`, cross-platform; `dotnet test PresentationGenerator.Tests`); UI code is not covered |
| Entry point | `Program.cs` (`Program.Main`, launches `Form1`) |

Key dependencies:

- `DocumentFormat.OpenXml` 3.5.1 (NuGet `PackageReference`, restored automatically on build)
- Windows Forms, supplied by the `Microsoft.NET.Sdk` with `UseWindowsForms` (`System.Windows.Forms`, `System.Drawing`)

## Getting Started

### Prerequisites

- Windows (the project targets `net10.0-windows`; running the WinForms app requires Windows).
- The **.NET 10 SDK** (provides `dotnet build` and the .NET 10 Windows Desktop runtime). See [Download .NET 10](https://dotnet.microsoft.com/download/dotnet/10.0).
- Optional: Visual Studio with the .NET desktop development workload, for the WinForms designer. See [Visual Studio downloads](https://visualstudio.microsoft.com/downloads/).
- Network access to NuGet on the first build, to restore `DocumentFormat.OpenXml` 3.5.1. No separate Open XML SDK install is needed. See [Open XML SDK on GitHub](https://github.com/dotnet/Open-XML-SDK) for documentation.
- Microsoft PowerPoint (or another `.pptx` viewer) to open the generated reports.

### Clone

```bash
git clone <repository-url>
cd PresentationGenerator
```

## Usage

### Build

On Windows, with the .NET 10 SDK:

```bash
dotnet build PresentationGenerator.csproj
```

The executable is written to `bin\Debug\net10.0-windows\PresentationGenerator.exe` (or `bin\Release\net10.0-windows\` with `-c Release`).

On Linux or macOS the project can be compiled (not run) by enabling Windows targeting:

```bash
dotnet build PresentationGenerator.csproj -p:EnableWindowsTargeting=true
```

> **Note:** The build has been verified on Linux with the flag above (0 warnings, 0 errors). Running the upgraded application has not been verified.

### Run

```bash
bin\Debug\net10.0-windows\PresentationGenerator.exe
```

In the window:

1. Browse to a template `.pptx` file (for example `Template\SharePoint Report.pptx`).
2. Select an output folder.
3. Click the generate button. The application copies the template to `Report_<timestamp>.pptx` in the output folder, applies the edits, and shows the resulting path as a clickable link that opens the file.

### Test

The `PresentationGenerator.Tests` xUnit project covers `PresentationXMLHelper` and runs on Linux and Windows. From the repository root:

```bash
dotnet test PresentationGenerator.Tests
```

Expected result: 17 passed, 1 skipped (the skip documents a [known issue](#known-limitations)). The tests run against temporary copies of the files in `Template/`. Always pass the project path: there is no `.sln` file, and adding one in the repository root would break a plain `dotnet build`.

The UI code (`Form1`, `Program`) is not covered by automated tests. Validate UI changes by building the project and running the application manually. See [`PresentationGenerator.Tests/README.md`](PresentationGenerator.Tests/README.md).

## Architecture

The application is a single WinForms project. `Form1` collects the template and output paths, then drives `PresentationXMLHelper` (an implementation of `IPresentation`) to edit the copied presentation.

```mermaid
flowchart LR
    Program["Program.Main"] --> Form1["Form1 (WinForms UI)"]
    Form1 -->|"copies template"| Report["Report_timestamp.pptx"]
    Form1 -->|"uses"| Helper["PresentationXMLHelper<br/>(implements IPresentation, IDisposable)"]
    Helper -->|"edits via Open XML SDK"| Report
    Helper -->|"reads chart from"| Charts["Template/Charts.xlsx"]
    Form1 -->|"load / save"| Settings["User settings<br/>(TemplatePath, OutputFolderPath)"]
    Template["Template/SharePoint Report.pptx"] -->|"input"| Form1
```

Report generation flow in `Form1.btnGenerateReport_Click`:

```mermaid
sequenceDiagram
    participant User
    participant Form1
    participant Helper as PresentationXMLHelper
    User->>Form1: Click generate
    Form1->>Form1: Validate template exists
    Form1->>Form1: Copy template to Report_timestamp.pptx
    Form1->>Helper: Open copy for editing
    Form1->>Helper: SetCurrentSlide + SubstituteText
    Form1->>Helper: InsertDataIntoTable
    Form1->>Helper: ReplaceChart
    Form1->>Helper: DeleteSlide
    Form1->>Helper: Dispose (saves and closes)
    Form1-->>User: Show output path link
```

### `IPresentation` operations

| Member | Description |
|---|---|
| `SlideCount` | Number of slides in the presentation. |
| `SetCurrentSlide(int)` | Selects the slide (zero-based index) that later calls operate on. |
| `DeleteSlide()` | Removes the current slide, including custom show references. |
| `InsertDataIntoTable(DataTable)` | Writes rows into the first table on the current slide; the first table row is treated as a header and left untouched. |
| `SubstituteText(NameValueCollection)` | Replaces named placeholders such as `<%KEY%>`. |
| `SubstituteText(string[])` | Replaces positional placeholders such as `<%0%>`, `<%1%>`. |
| `ReplaceChart(string, string)` | Replaces the chart on the current slide with the chart from a named worksheet in an Excel workbook. |

## Project Structure

```text
PresentationGenerator/
├── PresentationGenerator.csproj   # SDK-style project (net10.0-windows, NuGet reference)
├── Program.cs                     # Entry point (STAThread Main)
├── Form1.cs                       # UI event handlers and report generation logic
├── Form1.Designer.cs              # Designer-generated UI layout
├── Form1.resx                     # Form resources
├── IPresentation.cs               # Presentation editing interface
├── PresentationXMLHelper.cs       # Open XML SDK implementation of IPresentation
├── PresentationGenerator.Tests/   # xUnit tests for PresentationXMLHelper (net10.0)
├── Properties/                    # AssemblyInfo, Resources, Settings (and designer files)
└── Template/                      # Input assets: SharePoint Report.pptx, Charts.xlsx
```

## Configuration

User-scope settings are defined in `Properties/Settings.settings` (with the generated `Properties/Settings.Designer.cs`). `app.config` no longer exists; at run time the values are stored in the per-user `user.config` managed by .NET, so values saved by the old .NET Framework build do not carry over.

| Setting | Purpose |
|---|---|
| `TemplatePath` | Last template path; bound to the template text box. |
| `OutputFolderPath` | Last output folder; bound to the output folder text box. |
| `s` | Defined but its purpose is not documented in the repository; preserved as written. |

Settings are saved when the form closes.

## Template Placeholders

Text placeholders in a slide's text runs use the `<% %>` delimiters, and a text run must consist of only the placeholder:

- Named: `<%INVENTORYDATE%>` (letters, digits, and underscore allowed in the key)
- Positional: `<%0%>`, `<%1%>`, ... (numeric index into the supplied `string[]`)

Placeholders not present on the slide are silently ignored. Table insertion requires the slide's table to already have enough rows and columns for the data.

## Development

- Source files use the `*.cs` pattern and tab indentation, with the `PresentationGenerator` namespace and `PascalCase` members. Private fields in `PresentationXMLHelper` use a leading underscore (`_currentDocument`).
- New `.cs` and `.resx` files are picked up automatically by SDK globbing; do not add `Compile` items by hand.
- Validate changes with `dotnet build PresentationGenerator.csproj` (add `-p:EnableWindowsTargeting=true` on Linux or macOS), `dotnet test PresentationGenerator.Tests`, and a manual run of the application for UI changes.
- New code in `PresentationXMLHelper.cs` should come with tests in `PresentationGenerator.Tests`.
- `PresentationGenerator.csproj` excludes `PresentationGenerator.Tests\**` from SDK globbing; keep that exclusion.

For task-specific repository navigation, see [`.github/AGENTS.md`](.github/AGENTS.md).

## Known Limitations

These describe current behavior, not intended design:

- `Form1.btnGenerateReport_Click` contains hard-coded sample data (slide indexes, table rows, user names, and values).
- It also hard-codes an absolute path to the chart workbook: `D:\Workbench\ShortThings\PresentationGenerator\PresentationGenerator\Template\Charts.xlsx`. This must be changed to a valid local path for chart replacement to succeed.
- `Template\SharePoint Report.pptx` and `Template\Charts.xlsx` are both `None` items in `PresentationGenerator.csproj`, so they are not copied to the output; the application reads them by path.
- The upgraded application has been built but not run; behavior after the move to `net10.0-windows` and Open XML SDK 3.5.1 is unverified.
- `PresentationXMLHelper.ReplaceChart` has a known bug: it uses the workbook's sheet relationship id (`rId3` for `Application Complexity`) to look up the chart in the sheet's drawing part (where the chart is `rId1`), so it throws `ArgumentOutOfRangeException` for every worksheet except the first, `Data Modified`. `Form1` uses `Application Complexity`. The skipped test `ReplaceChart_ApplicationComplexityWorksheet_Succeeds` documents it.
- Automated tests cover `PresentationXMLHelper` only; the UI (`Form1`, `Program`) is validated manually. No solution file, license file, or CI configuration exists.
- `IPresentation.cs` carries a copyright header naming "CASAHL Technology"; this is recorded as written.
