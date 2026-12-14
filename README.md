# PresentationGenerator

PresentationGenerator is a cross-platform desktop application that generates `.pptx` reports from a PowerPoint template. Its Avalonia UI runs on Windows, Linux, and macOS, and its report editing uses the Open XML SDK.

## Requirements

- .NET 10 SDK
- Windows, Linux, or macOS with a graphical desktop session
- Microsoft PowerPoint or another compatible `.pptx` viewer to open generated reports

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

## Report generation

`MainWindow` validates the selected paths, copies the template to `Report_<timestamp>.pptx`, then uses `PresentationXMLHelper` to replace placeholders, fill tables, replace a chart, and delete a slide. The sample values and slide indexes are currently hard-coded.

`PresentationXMLHelper` implements `IPresentation` and edits the copied deck with `DocumentFormat.OpenXml`. Its tests compile the same helper sources and run on .NET 10:

```bash
dotnet test PresentationGenerator.Tests/PresentationGenerator.Tests.csproj
```

The suite currently has 17 passing tests and one skipped test documenting the known chart relationship issue described below.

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
```

## Known limitations

- The UI currently uses hard-coded sample data and slide indexes.
- `PresentationXMLHelper.ReplaceChart` uses a worksheet relationship id to look up a chart in a drawing part. As a result, replacing the `Application Complexity` chart fails; the skipped `ReplaceChart_ApplicationComplexityWorksheet_Succeeds` test documents this existing issue.
- The UI has no automated test coverage; build and run the app on each target desktop OS when changing UI behavior.
