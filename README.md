# PresentationGenerator

PresentationGenerator is a cross-platform desktop application that generates `.pptx` reports from a PowerPoint template. Its Avalonia UI runs on Windows, Linux, and macOS, and its report editing uses the Open XML SDK.

## Table of Contents

- [Requirements](#requirements)
- [Build and run](#build-and-run)
- [Use](#use)
- [Architecture](#architecture)
- [Report generation](#report-generation)
- [Template placeholders](#template-placeholders)
- [Dependencies](#dependencies)
- [Project structure](#project-structure)
- [Development](#development)
- [Known limitations](#known-limitations)

## Requirements

- [.NET 10 SDK](https://dotnet.microsoft.com/download/dotnet/10.0) (`net10.0`)
- Windows, Linux, or macOS with a graphical desktop session
- Microsoft PowerPoint or another compatible `.pptx` viewer to open generated reports

There is no `.sln` file, so always pass the project path to `dotnet` commands. NuGet packages are restored automatically by `dotnet build`.

## Build and run

From the repository root:

```bash
dotnet build PresentationGenerator.csproj
dotnet run --project PresentationGenerator.csproj
```

The project targets `net10.0` and `AnyCPU`. Avalonia provides the cross-platform desktop UI. The template presentation and chart workbook are copied to the build output under `Template/`.

The app remembers the last template and output folder in a per-user `settings.json` file under the operating system's application-data directory.

## Use

1. Select a `.pptx` template.
2. Select an existing output folder.
3. Generate the report. The resulting path appears in the window; select **Open report** to launch it with the system's default presentation viewer.

## Architecture

The application is a single Avalonia desktop project. `Program` starts Avalonia, `App` opens `MainWindow`, and `MainWindow` coordinates the report flow. `MainWindow` loads and saves paths through `UserSettings` and edits the copied deck through `PresentationXMLHelper`, which implements the `IPresentation` interface and uses `DocumentFormat.OpenXml`.

```mermaid
flowchart TD
    Program["Program.cs<br/>Main / BuildAvaloniaApp"] --> App["App.axaml(.cs)<br/>Application"]
    App --> MainWindow["MainWindow.axaml(.cs)<br/>UI and report flow"]
    MainWindow -->|Load / Save| UserSettings["UserSettings<br/>settings.json"]
    MainWindow -->|uses| Helper["PresentationXMLHelper"]
    Helper -.->|implements| IPresentation["IPresentation"]
    Helper -->|edits .pptx| OpenXml["DocumentFormat.OpenXml"]
    MainWindow -->|copies| Template["Template/<br/>SharePoint Report.pptx"]
    MainWindow -->|passes path to| Charts["Template/Charts.xlsx"]
    Helper -->|ReplaceChart reads| Charts
```

Report generation follows this sequence:

```mermaid
sequenceDiagram
    actor User
    participant MW as MainWindow
    participant US as UserSettings
    participant H as PresentationXMLHelper
    User->>MW: Open app
    MW->>US: Load()
    User->>MW: Select template and output folder
    User->>MW: Generate report
    MW->>MW: Validate paths, copy template to Report_timestamp.pptx
    MW->>H: SetCurrentSlide, SubstituteText, InsertDataIntoTable, ReplaceChart, DeleteSlide
    H-->>MW: Edited .pptx saved on Dispose
    MW-->>User: Show path and Open report button
    User->>MW: Close window
    MW->>US: Save()
```

| Component | Responsibility |
|---|---|
| `Program` | Desktop entry point; configures Avalonia with platform detection |
| `App` | Loads `App.axaml` and sets `MainWindow` as the desktop main window |
| `MainWindow` | File and folder pickers, path validation, report generation, opening the report, saving settings on close |
| `UserSettings` | Loads and saves `TemplatePath` and `OutputFolderPath` as JSON |
| `IPresentation` | Contract for slide selection and deletion, text substitution, table filling, and chart replacement |
| `PresentationXMLHelper` | Open XML implementation of `IPresentation`; `IDisposable`, so callers use `using` |

The `IPresentation` contract:

```csharp
public interface IPresentation
{
	int SlideCount { get; }
	void SetCurrentSlide(int slideIndex);
	void DeleteSlide();
	void InsertDataIntoTable(DataTable tableData);
	void SubstituteText(NameValueCollection nameValuePairs);
	void SubstituteText(string[] values);
	void ReplaceChart(string workbookFilePath, string worksheetName);
}
```

## Report generation

`MainWindow` validates the selected paths, copies the template to `Report_<timestamp>.pptx`, then uses `PresentationXMLHelper` to replace placeholders, fill tables, replace a chart, and delete a slide. The sample values and slide indexes are currently hard-coded.

`PresentationXMLHelper` implements `IPresentation` and edits the copied deck with `DocumentFormat.OpenXml`. Its tests compile the same helper sources and run on .NET 10:

```bash
dotnet test PresentationGenerator.Tests/PresentationGenerator.Tests.csproj
```

The suite currently has 17 passing tests and one skipped test documenting the known chart relationship issue described below.

## Template placeholders

`PresentationXMLHelper` replaces text placeholders delimited by `<%` and `%>`:

- Named placeholders, such as `<%INVENTORYDATE%>`, are matched by key through `SubstituteText(NameValueCollection)`.
- Positional placeholders contain only digits and are filled from an array through `SubstituteText(string[])`.

## Dependencies

NuGet packages referenced by `PresentationGenerator.csproj`:

| Package | Version | Purpose |
|---|---|---|
| `Avalonia` | 12.2.1 | Cross-platform UI framework |
| `Avalonia.Desktop` | 12.2.1 | Desktop application lifetime and platform support |
| `Avalonia.Themes.Fluent` | 12.2.1 | Fluent theme |
| `DocumentFormat.OpenXml` | 3.5.1 | Reading and editing `.pptx` files |

The test project uses xUnit with `Microsoft.NET.Test.Sdk` and `coverlet.collector`.

## Project structure

```text
PresentationGenerator.csproj     Avalonia desktop app, net10.0 / AnyCPU
Program.cs                       Avalonia desktop entry point
App.axaml                        Application theme and startup
MainWindow.axaml                 Cross-platform report-generation UI
MainWindow.axaml.cs              UI events and report generation flow
UserSettings.cs                  Per-user settings persistence
IPresentation.cs                 Presentation editing interface
PresentationXMLHelper.cs         Open XML implementation
PresentationGenerator.Tests/     xUnit tests for PresentationXMLHelper
Template/                        Sample presentation and chart workbook
Properties/AssemblyInfo.cs       Assembly attributes (GenerateAssemblyInfo is false)
```

## Development

- Follow the conventions in the existing source: tab indentation, Allman braces, the `PresentationGenerator` namespace, and explicit `using` directives (`ImplicitUsings` and `Nullable` are disabled).
- No formatter or linter is configured; use `dotnet build PresentationGenerator.csproj` to check for errors and warnings.
- New and changed `PresentationXMLHelper` behavior should have tests in `PresentationGenerator.Tests`. Tests must work on temporary copies and never write into `Template/`.
- Validate UI changes by running the app and generating a report from the template.

For task-specific repository navigation, see [`.github/AGENTS.md`](.github/AGENTS.md).

See [CONTRIBUTING.md](CONTRIBUTING.md) for the contribution workflow, [`PresentationGenerator.Tests/README.md`](PresentationGenerator.Tests/README.md) for the tests, and [`Template/README.md`](Template/README.md) for the template assets.

## Known limitations

- The UI currently uses hard-coded sample data and slide indexes.
- `PresentationXMLHelper.ReplaceChart` uses a worksheet relationship id to look up a chart in a drawing part. As a result, replacing the `Application Complexity` chart fails; the skipped `ReplaceChart_ApplicationComplexityWorksheet_Succeeds` test documents this existing issue.
- The UI has no automated test coverage; build and run the app on each target desktop OS when changing UI behavior.
