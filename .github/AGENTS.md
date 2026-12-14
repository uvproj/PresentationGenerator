<!-- AI-READY:START progressive-disclosure -->
# Agent Guide

Current state: an SDK-style C# WinForms project (`PresentationGenerator.csproj`, `net10.0-windows`, `x86`, `WinExe`, .NET SDK). Its Open XML code has an xUnit test project (`PresentationGenerator.Tests`, `net10.0`); the UI is validated by a manual run. There is no solution file (always pass the project path to `dotnet`).

## Start Here

1. Read this file first — it is the entry point for all agent navigation.
2. Match your task to a route in the Task Router below.
3. Read only the referenced guidance for that route — do not browse the entire repository.
4. Inspect the relevant code before creating new patterns; for `PresentationXMLHelper` changes, copy the style of the adjacent tests in `PresentationGenerator.Tests`.
5. Run the narrowest applicable validation (build, then `dotnet test PresentationGenerator.Tests`; a manual run of the application for UI changes).

## Task Router

| Task | Read first | Inspect | Validate |
|---|---|---|---|
| Build, run, or test the project | [`README.md`](../README.md) | `PresentationGenerator.csproj`, `Program.cs` | `dotnet build PresentationGenerator.csproj` (Linux: add `-p:EnableWindowsTargeting=true`), then `dotnet test PresentationGenerator.Tests` |
| Application feature, bug fix, or refactoring | [`README.md`](../README.md), [`CONTRIBUTING.md`](../CONTRIBUTING.md) | `Form1.cs`, `Form1.Designer.cs`, `PresentationXMLHelper.cs`, `IPresentation.cs`, `Program.cs` | Build command above, `dotnet test PresentationGenerator.Tests`, then manual run of the WinForms app for UI changes |
| Test change (add or update tests) | [`PresentationGenerator.Tests/README.md`](../PresentationGenerator.Tests/README.md), [`CONTRIBUTING.md`](../CONTRIBUTING.md) | `PresentationGenerator.Tests/PresentationXMLHelperTests.cs`, `PresentationGenerator.Tests/PresentationGenerator.Tests.csproj`, `PresentationXMLHelper.cs` | `dotnet test PresentationGenerator.Tests` |
| Template or chart asset change | [`Template/README.md`](../Template/README.md), [`README.md`](../README.md) | `Template/`, `Form1.cs`, `PresentationXMLHelper.cs` | `dotnet test PresentationGenerator.Tests` (the tests use the template files), then manual run: generate a report and open the output `.pptx` |
| Configuration or user settings change | [`README.md`](../README.md), [`Properties/README.md`](../Properties/README.md) | `Properties/Settings.settings`, `Properties/Settings.Designer.cs` | Build command above (UI is not covered by `dotnet test`; run the app manually) |
| Dependency or build manifest change | [`README.md`](../README.md) | `PresentationGenerator.csproj`, `PresentationGenerator.Tests/PresentationGenerator.Tests.csproj` | Build command above, then `dotnet test PresentationGenerator.Tests` |
| Documentation update | [`CONTRIBUTING.md`](../CONTRIBUTING.md) | Affected markdown files | Internal link validation |

## Repository Map

| Area | Purpose | Guidance |
|---|---|---|
| `.` (repository root) | Main source tree: WinForms code (`Program.cs`, `Form1*.cs`, `IPresentation.cs`, `PresentationXMLHelper.cs`), `PresentationGenerator.csproj` | [`README.md`](../README.md) |
| `PresentationGenerator.Tests/` | xUnit tests for `PresentationXMLHelper` (`net10.0`, cross-platform; links `IPresentation.cs` and `PresentationXMLHelper.cs`) | [`PresentationGenerator.Tests/README.md`](../PresentationGenerator.Tests/README.md) |
| `Properties/` | Assembly metadata, embedded resources, and user settings (including generated designer files) | [`Properties/README.md`](../Properties/README.md) |
| `Template/` | Input assets for report generation (`SharePoint Report.pptx`, `Charts.xlsx`) | [`Template/README.md`](../Template/README.md) |

## Global Constraints

- Follow the coding conventions and contribution process in [`CONTRIBUTING.md`](../CONTRIBUTING.md).
- Document and preserve the current target (`net10.0-windows`, SDK-style project) unless the task is explicitly an upgrade.
- SDK globbing picks up new `.cs` and `.resx` files automatically: do not add `Compile` items by hand.
- Do not hand-edit designer-generated files (`Form1.Designer.cs`, `Properties/*.Designer.cs`) except through the designer or settings tooling.
- Preserve project shorthand and names exactly as written (for example the `s` setting and the "CASAHL Technology" header in `IPresentation.cs`); do not expand or reinterpret them.
- The app runs on Windows only. Build with the .NET 10 SDK; `DocumentFormat.OpenXml` 3.5.1 comes from NuGet. Linux builds need `-p:EnableWindowsTargeting=true`. Running the app is unverified.
- The main project excludes `PresentationGenerator.Tests\**` from SDK globbing; keep that exclusion. Do not add a `.sln` in the repository root (it breaks plain `dotnet build`).
- New code in `PresentationXMLHelper.cs` should get tests in `PresentationGenerator.Tests`. Known bug: `ReplaceChart` fails for every worksheet except the first (`Data Modified`), including `Application Complexity` used by `Form1`; it is covered by a skipped test. See [`README.md`](../README.md) Known Limitations.
- Do not duplicate content already in a folder README — cross-reference instead.

## Documentation Update Rules

- Update a folder README when adding a major new component to that folder.
- Regenerate this file with the AI Ready workflow when the repository structure changes significantly (for example after changing the target framework).
- Preserve all content outside the `<!-- AI-READY:START/END progressive-disclosure -->` markers.
<!-- AI-READY:END progressive-disclosure -->
