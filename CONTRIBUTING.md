# Contributing to PresentationGenerator

Thank you for your interest in contributing! This document provides guidelines and instructions for contributing to this project.

> For task routing, begin with `.github/AGENTS.md`. For local subsystem rules,
> follow the README in the affected directory. This document governs contribution
> process, review expectations, and repository-wide development practices.

PresentationGenerator is a Windows-only WinForms desktop application targeting `net10.0-windows`. It is built with an SDK-style `PresentationGenerator.csproj` and edits `.pptx` files with the Open XML SDK (`DocumentFormat.OpenXml` 3.5.1, restored from NuGet). This guide describes the **current** state of the project, not a future one.

## Table of Contents

- [Code of Conduct](#code-of-conduct)
- [Getting Started](#getting-started)
- [Development Workflow](#development-workflow)
- [Coding Standards](#coding-standards)
- [Testing Requirements](#testing-requirements)
- [Submitting Changes](#submitting-changes)
- [Reporting Issues](#reporting-issues)
- [Community](#community)

## Code of Conduct

This repository does not currently include a code of conduct file. Be respectful and constructive in all issues, commits, and reviews.

## Getting Started

### Prerequisites

Before contributing, ensure you have:

- Windows (the project is `WinExe`, uses `System.Windows.Forms`, and targets `x86`)
- The .NET 10 SDK (`dotnet build` restores the `DocumentFormat.OpenXml` NuGet package automatically; no separate Open XML SDK install is needed)
- Optional: Visual Studio with the .NET desktop development workload, for the WinForms designer
- Microsoft Office or a compatible viewer to open generated `.pptx` files (for manual checking)
- Git installed and configured
- A GitHub account

### Fork and Clone

1. **Fork the repository** at <https://github.com/uvproj/PresentationGenerator>.

2. **Clone your fork:**

```bash
git clone {yourForkUrl}
cd PresentationGenerator
```

3. **Add upstream remote:**

```bash
git remote add upstream https://github.com/uvproj/PresentationGenerator
```

4. **Create a branch** for your work (the default branch is `main`):

```bash
git checkout -b feature/your-feature-name
# or
git checkout -b fix/issue-number-description
```

### Set Up Development Environment

Follow the setup instructions in the main [README.md](README.md).

Quick setup:

> **Note**: The build has been verified on Linux with the `EnableWindowsTargeting` flag (0 warnings, 0 errors). Running the upgraded application has not been verified.

```bash
# Build on Windows with the .NET 10 SDK (restores NuGet packages automatically)
dotnet build PresentationGenerator.csproj

# Build on Linux or macOS (compile only; the app cannot run there)
dotnet build PresentationGenerator.csproj -p:EnableWindowsTargeting=true
```

There is no `.sln` file; build the `.csproj` directly or open it in Visual Studio. Always pass the project path to `dotnet` commands: a `.sln` in the repository root would break a plain `dotnet build`.

Run the automated tests (they work on Linux and Windows):

```bash
dotnet test PresentationGenerator.Tests
```

**Verify everything works:**

> **Note**: This command has not been verified in the current environment.

```bash
bin\Debug\net10.0-windows\PresentationGenerator.exe
# The "PresentationGenerator" form (Form1) should open without errors
```

To exercise the app, choose a template (for example `Template/SharePoint Report.pptx`) and an output folder, then generate a report. See [Known Limitations](#known-limitations) before doing so.

### Known Limitations

Be aware of the following current behavior when making changes:

- `Form1.cs` (`btnGenerateReport_Click`) contains hard-coded sample data: slide indexes, table rows, and user names.
- `Form1.cs` references a hard-coded absolute path to `Template\Charts.xlsx` (`D:\Workbench\ShortThings\PresentationGenerator\PresentationGenerator\Template\Charts.xlsx`). Update it locally to point at your checkout if you run the chart-replacement flow. Do not commit a different machine-specific path.
- `Template/SharePoint Report.pptx` and `Template/Charts.xlsx` are both `None` items in `PresentationGenerator.csproj`; they are not copied to the output.
- `Properties/Settings.settings` (and the generated `Settings.Designer.cs`) define user-scope settings `TemplatePath`, `OutputFolderPath`, and `s`. `app.config` no longer exists; user values are stored in the per-user .NET `user.config`, so values saved by the old build do not carry over. The purpose of `s` is not documented; leave it as written.
- `PresentationXMLHelper.ReplaceChart` has a known bug: it uses the workbook's sheet relationship id (`rId3` for `Application Complexity`) to look up the chart in the sheet's drawing part (where the chart is `rId1`), so it throws `ArgumentOutOfRangeException` for every worksheet except the first, `Data Modified`. `Form1` uses `Application Complexity`. The skipped test `ReplaceChart_ApplicationComplexityWorksheet_Succeeds` documents it.
- Automated tests cover `PresentationXMLHelper` only; the UI is validated manually. There is no CI configuration.

## Development Workflow

### Branch Naming Convention

Use descriptive branch names following this pattern:

- `feature/short-description` - New features
- `fix/issue-number-description` - Bug fixes
- `docs/what-changed` - Documentation updates
- `refactor/what-changed` - Code refactoring

**Examples:**
- `feature/add-slide-reordering`
- `fix/12-template-path-not-saved`
- `docs/update-readme`

### Keep Your Fork Updated

Regularly sync with the upstream repository:

```bash
# Fetch upstream changes
git fetch upstream

# Update your main branch
git checkout main
git merge upstream/main

# Push to your fork
git push origin main
```

### Making Changes

1. **Work in your feature branch:**

```bash
git checkout feature/your-feature-name
```

2. **Make focused commits:**

```bash
git add PresentationXMLHelper.cs
git commit -m "fix: handle missing slide in SetCurrentSlide"
```

3. **Keep commits atomic** - Each commit should represent one logical change.
4. **Write clear commit messages** - See [Commit Message Guidelines](#commit-message-guidelines).
5. **Keep the `.csproj` in sync only when needed** - This is an SDK-style project, so new `.cs` and `.resx` files are picked up automatically by globbing; do not add `Compile` items. Add an explicit `<None>` (or similar) item only for non-code assets such as template files, and keep the existing designer generator wiring intact.
6. **Do not hand-edit generated files** - `Form1.Designer.cs`, `Properties/Resources.Designer.cs`, and `Properties/Settings.Designer.cs` are produced by Visual Studio designers/generators. Change `Form1`'s layout in the WinForms designer, resources in `Properties/Resources.resx`, and settings in `Properties/Settings.settings`.

### Commit Message Guidelines

The existing history (for example `Initial checkin`) does not follow a convention. New commits should follow the [Conventional Commits](https://www.conventionalcommits.org/) specification:

**Format:**
```text
<type>(<scope>): <subject>

<body>

<footer>
```

**Types:**
- `feat` - New feature
- `fix` - Bug fix
- `docs` - Documentation changes
- `style` - Formatting only
- `refactor` - Code changes that neither fix bugs nor add features
- `test` - Adding or updating tests
- `chore` - Maintenance tasks, dependency updates

**Example:**

```text
fix(helper): validate slide index before access

Throw ArgumentOutOfRangeException from SetCurrentSlide when the
index is outside the slide list.
```

**Rules:**
- Use present tense and imperative mood ("add feature", not "added feature")
- First line ≤50 characters
- Body lines ≤72 characters
- Reference issues and PRs when applicable

## Coding Standards

### Style Guide

There is no formatter or linter configuration in the repository. Follow the conventions already present in the source files (`Form1.cs`, `PresentationXMLHelper.cs`, `IPresentation.cs`, `Program.cs`):

**General:**
- Use **tabs** for indentation
- Opening braces on a new line (Allman style)
- Place `using` directives inside the `namespace PresentationGenerator` block in the helper and interface files (as in `PresentationXMLHelper.cs` and `IPresentation.cs`)
- All code lives in the `PresentationGenerator` namespace
- Source files are UTF-8 with a byte order mark; `.gitattributes` sets `* text=auto` (line endings are normalized by git)
- Target `net10.0-windows`; `ImplicitUsings` and `Nullable` are disabled, so keep explicit `using` directives and the existing non-nullable-annotation style

**Naming Conventions:**

- Types, methods, and properties: `PascalCase` (`PresentationXMLHelper`, `SetCurrentSlide`, `SlideCount`)
- Interfaces: `I` prefix (`IPresentation`)
- Private fields: `_camelCase` (`_currentDocument`, `_slideCount`)
- Constants: `UPPER_SNAKE_CASE` (`STARTING_DELIMITER`, `KEY_FORMAT`)
- Parameters and locals: `camelCase` (`slideIndex`, `reportFileName`)
- WinForms controls: short type prefix plus a name (`btnGenerateReport`, `txtTemplate`); event handlers are `<control>_<Event>` (`btnBrowseTemplate_Click`)
- Existing project shorthand (for example `XML` in `PresentationXMLHelper`, and the `s` setting) is kept as written; do not rename or expand it in a drive-by change

```csharp
// Example from PresentationXMLHelper.cs
const string STARTING_DELIMITER = "<%";

PresentationDocument _currentDocument = null;

public void SetCurrentSlide(int slideIndex)
{
	if (slideIndex < 0 || slideIndex >= _slideCount)
		throw new ArgumentOutOfRangeException("slideIndex");
}
```

**Comments:**
- Public members in the helper use XML documentation comments (`/// <summary>`, `/// <param>`). Add them to new public members.
- Dispose Open XML documents and other `IDisposable` resources deterministically (`PresentationXMLHelper` implements `IDisposable`; callers use `using`).

### Linting and Formatting

No lint or format command is configured. Before committing, build to check for errors and warnings (add `-p:EnableWindowsTargeting=true` on Linux or macOS):

```bash
dotnet build PresentationGenerator.csproj
```

No pre-commit hook is configured. Keep formatting changes out of functional commits so diffs stay reviewable.

## Testing Requirements

Automated tests use xUnit in the `PresentationGenerator.Tests` project (`net10.0`, cross-platform). They cover `PresentationXMLHelper` against temporary copies of the files in `Template/`; see [`PresentationGenerator.Tests/README.md`](PresentationGenerator.Tests/README.md). The UI (`Form1`, `Program`) is not covered and is validated manually.

- Run `dotnet test PresentationGenerator.Tests` from the repository root. All tests must pass (17 pass, 1 skipped; the skip is the known `ReplaceChart` issue).
- New code in `PresentationXMLHelper.cs` (and changes to its behavior) should get tests in `PresentationGenerator.Tests`. When fixing the known `ReplaceChart` issue, remove the `Skip` from its test.
- Never write into `Template/` from a test; work on temporary copies.
- Build the project in the `Debug|x86` configuration and confirm there are no new errors or warnings.
- For UI changes, run the application manually. Select a template and output folder, generate a report, and open the resulting `.pptx` in PowerPoint to confirm it is valid and shows the expected substitutions, tables, and charts.
- Confirm the `TemplatePath` and `OutputFolderPath` settings persist after closing and reopening the form (`Form1_FormClosing` saves them).
- Describe the test results and any manual steps you ran in your pull request.

## Submitting Changes

### Before You Submit

- [ ] The project builds in `Debug|x86` (and `Release|x86` when you change build settings)
- [ ] `dotnet test PresentationGenerator.Tests` passes
- [ ] New or changed `PresentationXMLHelper` code has tests
- [ ] For UI changes, you manually ran the app and generated a report from the template
- [ ] New files are added to `PresentationGenerator.csproj`
- [ ] No machine-specific paths, credentials, or generated output (`bin/`, `obj/`, generated `.pptx` reports) are committed
- [ ] Documentation is updated when behavior, build steps, or dependencies change

### Pull Request Process

1. **Push your branch:**

```bash
git push origin feature/your-feature-name
```

2. **Open a pull request** against `main` at <https://github.com/uvproj/PresentationGenerator>.

3. **Describe your change:** what changed, why, and how you verified it (`dotnet test` results and, for UI changes, the manual steps you ran).

4. **Respond to review feedback** with additional commits; avoid force-pushing over reviewed history unless asked.

### Review Expectations

- Changes should be small and focused on a single concern
- Reviewers check that the change builds, follows the conventions above, and does not widen the hard-coded values listed in [Known Limitations](#known-limitations)
- Dependency or target framework changes (for example changing `TargetFramework` or upgrading the `DocumentFormat.OpenXml` package) should be proposed in their own pull request, separate from feature work

## Reporting Issues

Open an issue at <https://github.com/uvproj/PresentationGenerator/issues> and include:

- A clear description of the problem or request
- Steps to reproduce, including the template file used
- Expected and actual behavior (attach the error message shown by the form if any)
- Your environment: Windows version, .NET SDK/runtime version, `DocumentFormat.OpenXml` package version, and Office version

Do not attach confidential presentations or data. Remove sensitive content from templates before sharing.

## Community

Use GitHub issues and pull requests on <https://github.com/uvproj/PresentationGenerator> for questions and discussion. No other community channels are documented.
