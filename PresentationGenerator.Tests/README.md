# PresentationGenerator.Tests

> xUnit test project for `PresentationXMLHelper`, the Open XML implementation of `IPresentation`. It targets `net10.0` and runs on Linux and Windows.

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
- [Dependencies](#dependencies)
- [Development Guidelines](#development-guidelines)
- [Troubleshooting](#troubleshooting)
- [Related Documentation](#related-documentation)
- [Quick Reference](#quick-reference)

## Purpose

This folder holds the automated tests for the report-editing code in the repository root:

- `PresentationXMLHelperTests.cs` exercises `PresentationXMLHelper` (slide selection, text substitution, table filling, chart replacement, slide deletion, and an end-to-end report flow) against temporary copies of the files in `../Template/`.
- `PresentationGenerator.Tests.csproj` is the SDK-style test project.

The Avalonia UI (`MainWindow`, `Program`) is not covered; validate it by building and running the application (see [../README.md](../README.md)).

## Contents

### File Structure

```mermaid
flowchart LR
    root["📁 PresentationGenerator.Tests/"]:::root

    root --> proj["⚙️ PresentationGenerator.Tests.csproj<br>Test project (net10.0, xUnit)"]:::core
    root --> tests["📄 PresentationXMLHelperTests.cs<br>Tests for PresentationXMLHelper"]:::file
    root --> readme["📘 README.md<br>This file"]:::doc

    proj -. "linked Compile Include" .-> src["📄 ../IPresentation.cs<br>../PresentationXMLHelper.cs"]:::ext
    proj -. "copied to output" .-> tpl["📊 ../Template/*.pptx, *.xlsx"]:::ext

    classDef root fill:#e8f4f8,stroke:#5a9ab0,color:#000000
    classDef file fill:#fff8e8,stroke:#b8a050,color:#000000
    classDef core fill:#e8f8e8,stroke:#5a9a5a,color:#000000
    classDef ext  fill:#eeeeee,stroke:#888888,color:#000000
    classDef doc  fill:#f8e8f8,stroke:#a060a0,color:#000000
```

### Key Files

| File | Purpose | Notes |
|------|---------|-------|
| `PresentationGenerator.Tests.csproj` | Test project definition | Targets `net10.0`; links `IPresentation.cs` and `PresentationXMLHelper.cs` with `Compile Include`; copies `Template/*.pptx` and `Template/*.xlsx` to the output. |
| `PresentationXMLHelperTests.cs` | xUnit tests (17 pass, 1 skipped) | Each test works on temporary copies of `SharePoint Report.pptx` and `Charts.xlsx`, deleted on dispose. |

## Overview

### What's Inside

- **Linked sources:** the application is a cross-platform `AnyCPU` desktop executable, so the two Open XML source files are compiled directly into the test assembly rather than referencing the UI project. Edits to those files are tested without any extra step.
- **Template-backed tests:** the real template and chart workbook are used as fixtures, so the tests also guard the slide indexes the application relies on (0, 2, 3 and 8).

### Known Issue

`PresentationXMLHelper.ReplaceChart` uses the workbook's sheet relationship id (for example `rId3` for `Application Complexity`) to look up the chart in the sheet's drawing part (where the chart is `rId1`). It therefore throws `ArgumentOutOfRangeException` for every worksheet except the first one, `Data Modified`. `MainWindow` uses `Application Complexity`.

This is covered by the skipped test `ReplaceChart_ApplicationComplexityWorksheet_Succeeds`. Fix the helper and remove the `Skip` argument in the same change. The other chart tests use `Data Modified` to avoid the bug.

## Usage

### When to Add Tests Here

- New or changed behavior in `PresentationXMLHelper` or `IPresentation`.
- Regressions found in report generation that can be reproduced against the template files.

### When NOT to Add Tests Here

- UI behavior in `MainWindow` or `Program`; these are validated by a manual run.
- Tests that write into `../Template/` or any path outside a temporary directory.

### Naming Conventions

- Test methods follow `Member_Scenario_ExpectedResult` (for example `SetCurrentSlide_OutOfRange_Throws`).
- Source files use tab indentation and the `PresentationGenerator.Tests` namespace, matching the application style.

## Dependencies

- `xunit` 2.9.3, `xunit.runner.visualstudio` 3.1.4, `Microsoft.NET.Test.Sdk` 17.14.1 and `coverlet.collector` 6.0.4 (NuGet).
- `DocumentFormat.OpenXml` 3.5.1 (NuGet), the same version as the application.
- The .NET 10 SDK. No Windows targeting flag is needed because this project targets plain `net10.0`.
- `PresentationGenerator.csproj` excludes `PresentationGenerator.Tests\**` from SDK globbing so the test files are not compiled into the application.

## Development Guidelines

- Always pass the project path: there is no `.sln` file, and adding one in the repository root would break a plain `dotnet build`.
- Do not modify files in `../Template/` from tests; copy them to a temporary directory first, as the existing tests do.
- Do not add `Compile` items for files in this folder to the main project; the exclusion in `PresentationGenerator.csproj` is intentional.
- When a new source file in the repository root must be tested, add another linked `Compile Include` to `PresentationGenerator.Tests.csproj`.
- Do not commit `bin/` or `obj/` output.

## Troubleshooting

| Symptom | Likely cause |
|---------|--------------|
| `FileNotFoundException` for a `.pptx` or `.xlsx` file | The template files were not copied to the test output; check the `Content Include` item in `PresentationGenerator.Tests.csproj`. |
| Duplicate type or compile errors in the main project | `PresentationGenerator.csproj` no longer excludes `PresentationGenerator.Tests\**`. |
| `dotnet build` at the root reports multiple project files | A `.sln` or second project file was added to the root; remove it or pass the project path. |
| 1 skipped test | Expected: it documents the known `ReplaceChart` issue above. |

## Related Documentation

- [Repository README](../README.md)
- [Agent guide](../.github/AGENTS.md)
- [Contributing](../CONTRIBUTING.md)
- [Template assets](../Template/README.md)

## Quick Reference

Run the tests from the repository root:

```bash
dotnet test PresentationGenerator.Tests
```

Expected result: 17 passed, 1 skipped.
