<!-- AI-READY:START progressive-disclosure -->
# Agent Guide

PresentationGenerator is a .NET 10 Avalonia desktop application targeting `net10.0` and `AnyCPU`. It uses Open XML to edit PowerPoint files. The xUnit test project targets `net10.0` and runs cross-platform. There is no solution file; pass the project path to `dotnet`.

## Start Here

1. Read this guide and route the task below.
2. Read the referenced README and inspect the relevant code before changing it.
3. Validate with `dotnet build PresentationGenerator.csproj` and, for report-editing changes, `dotnet test PresentationGenerator.Tests/PresentationGenerator.Tests.csproj`.

## Task Router

| Task | Read first | Inspect | Validate |
|---|---|---|---|
| Build, run, or test | [`README.md`](../README.md) | `PresentationGenerator.csproj`, `Program.cs` | Build and test commands above |
| Application or UI change | [`README.md`](../README.md), [`CONTRIBUTING.md`](../CONTRIBUTING.md) | `MainWindow.axaml`, `MainWindow.axaml.cs`, `App.axaml`, `PresentationXMLHelper.cs` | Build; run the UI on the target desktop OS |
| Report editing or test change | [`PresentationGenerator.Tests/README.md`](../PresentationGenerator.Tests/README.md) | `PresentationXMLHelper.cs`, `IPresentation.cs`, tests | `dotnet test PresentationGenerator.Tests/PresentationGenerator.Tests.csproj` |
| Template asset change | [`Template/README.md`](../Template/README.md) | `Template/`, `MainWindow.axaml.cs`, `PresentationXMLHelper.cs` | Run tests, build, and generate a sample report |
| User settings change | [`Properties/README.md`](../Properties/README.md) | `UserSettings.cs`, `MainWindow.axaml.cs` | Build and manually verify saved settings |
| Dependency or build manifest change | [`README.md`](../README.md) | `PresentationGenerator.csproj`, test project | Build and run tests |
| Documentation update | [`CONTRIBUTING.md`](../CONTRIBUTING.md) | Affected Markdown files | Check internal links |

## Repository Map

| Area | Purpose | Guidance |
|---|---|---|
| Repository root | Avalonia UI, Open XML report editing, and app project | [`README.md`](../README.md) |
| `PresentationGenerator.Tests/` | xUnit tests for `PresentationXMLHelper` | [`PresentationGenerator.Tests/README.md`](../PresentationGenerator.Tests/README.md) |
| `Properties/` | Assembly metadata | [`Properties/README.md`](../Properties/README.md) |
| `Template/` | Sample report and chart workbook | [`Template/README.md`](../Template/README.md) |

## Global Constraints

- The application targets `net10.0` / `AnyCPU`; Avalonia supplies the cross-platform desktop UI.
- SDK globbing includes source and AXAML files. Keep the exclusion of `PresentationGenerator.Tests\**` in the main project.
- Do not add a root `.sln`; it changes the behavior of a plain `dotnet build`.
- New or changed `PresentationXMLHelper` behavior should have tests. The known chart relationship issue is documented by a skipped test and in the root README.
- Do not duplicate content already documented in a folder README.

## Documentation Update Rules

- Update relevant READMEs when changing behavior, dependencies, build steps, or project structure.
- Preserve all content outside the `<!-- AI-READY:START/END progressive-disclosure -->` markers.
<!-- AI-READY:END progressive-disclosure -->
