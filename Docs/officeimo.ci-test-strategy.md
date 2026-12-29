# OfficeIMO CI and Test Strategy

This note records the current cleanup direction for OfficeIMO tests and build warnings. It is meant for maintainers working on CI, test placement, or warning policy.

## Dependency graph submission

`.github/workflows/dependency-submission.yml` restores explicit project sets
through PowerForge's shared dependency-submission action. Each native runner
exports only resolved asset graphs and a project-path index. Linux jobs import
those run-scoped artifacts, rebasing copied restore paths without changing package
identities or dependency edges. Read-only Linux jobs run a fixed, SHA-256-verified
Component Detection release and prepare snapshot JSON from its per-manifest
edges, preserving intermediate dependencies and manifest-specific scopes.

Pull requests validate restores, artifact import and snapshot generation with
read-only permissions. A separate write-enabled job uploads the prepared JSON
only on default-branch pushes and manual runs, with distinct Linux, Windows and
Apple correlators. The scanner does not run in that job. Submission
consumes artifacts from the same workflow run, without a cross-run privileged
handoff.

The Windows profile restores the normal solution, including its Windows-only
targets. Linux also restores the browser converter after installing `wasm-tools`.
The Apple profile installs `wasm-tools` before restoring the solution on macOS.
These are dependency restores, without
signing, native application launch or package publication. Projects and runtime
variants outside those explicit sets are not claimed as restored coverage.

Keep GitHub's automatic dependency submission, dependency graph and Dependabot
enabled. The controlled workflow adds explicit native-platform coverage alongside
the generated route. Verify all three restore profiles and their default-branch
snapshots, including Apple and browser dependencies. A successful controlled scan
does not settle a failed generated `submit-nuget` check. Diagnose that job's
restore environment separately; do not exclude platform projects or change their
target frameworks to make its Ubuntu restore succeed.

## Current Shape

The solution has domain projects such as `OfficeIMO.Word.Tests`, `OfficeIMO.Excel.Tests`, `OfficeIMO.PowerPoint.Tests`, `OfficeIMO.Visio.Tests`, `OfficeIMO.Rtf.Tests`, `OfficeIMO.Html.Tests`, `OfficeIMO.Reader.Tests`, `OfficeIMO.Pdf.Tests`, `OfficeIMO.Markdown.Tests`, `OfficeIMO.Drawing.Tests`, `OfficeIMO.Markup.Tests`, `OfficeIMO.GoogleWorkspace.Tests`, `OfficeIMO.Csv.Tests`, `OfficeIMO.VerifyTests`, and `OfficeIMO.MarkdownRenderer.Wpf.Tests`. Repo-wide contracts that intentionally span product areas live in `OfficeIMO.Shared.Tests`, and shared fixtures/helpers live under `OfficeIMO.TestAssets`.

`OfficeIMO.Tests` is retired as a test owner. It made sense while features were being built quickly, but it should not own product-domain suites or shared fixtures anymore. The CI workflow includes a guard that fails if root test sources or `Sources/OfficeIMO.Tests/OfficeIMO.Tests.csproj` come back.

`OfficeIMO.Word.Tests`, `OfficeIMO.Excel.Tests`, `OfficeIMO.PowerPoint.Tests`, `OfficeIMO.Visio.Tests`, `OfficeIMO.Rtf.Tests`, `OfficeIMO.Html.Tests`, `OfficeIMO.Reader.Tests`, `OfficeIMO.Pdf.Tests`, `OfficeIMO.Markdown.Tests`, `OfficeIMO.Drawing.Tests`, `OfficeIMO.Markup.Tests`, `OfficeIMO.GoogleWorkspace.Tests`, and `OfficeIMO.Shared.Tests` are real splits from the aggregate. `OfficeIMO.Word.Tests` owns the core Word API, Word PDF conversion, Word/Markdown round-trip conversion tests, Google Docs payload, and fixture contracts. `OfficeIMO.Excel.Tests` owns the Excel test sources, Excel image export, Excel PDF, Google Sheets payload, and Excel compatibility contracts. `OfficeIMO.PowerPoint.Tests` owns the PowerPoint presentation API, PowerPoint image export, and PowerPoint PDF conversion tests. `OfficeIMO.Visio.Tests` owns the Visio document, stencil, diagram, SVG/PNG export, validation, and visual baseline contracts. `OfficeIMO.Rtf.Tests` owns native RTF, Word RTF conversion, RTF Markdown, RTF PDF, lossless editor, tokenizer, syntax, and golden corpus contracts. `OfficeIMO.Html.Tests` owns shared HTML policy, HTML ingestion, HTML PDF, and Office-to-HTML bridge contracts. `OfficeIMO.Reader.Tests` owns the unified reader API, modular reader adapters, reader packaging guardrails, and golden reader fixtures. `OfficeIMO.Pdf.Tests` owns native PDF, PDF compliance/readback, PDF visual-quality, raster baseline, and PDF conversion scenario contracts. `OfficeIMO.Markdown.Tests` owns pure Markdown parsing, standards profiles, rendering, native/source-map behavior, HTML-to-Markdown, transcript rendering, golden fixtures, and Markdown conversion contracts that belong with the Markdown engine. `OfficeIMO.Drawing.Tests` owns shared Drawing primitives, raster/SVG rendering, image composition, sparkline rendering, shape presets, and architecture guardrails for Drawing consumers. `OfficeIMO.Markup.Tests` owns Office Markup parsing, emitters, and Word/Excel/PowerPoint export contracts for the Markup authoring surface. `OfficeIMO.GoogleWorkspace.Tests` owns Google Workspace credential, diagnostics, and Google Docs/Google Sheets transport-boundary contracts. `OfficeIMO.Shared.Tests` owns repo-wide dependency, workflow, conversion-option, font, path, and cross-application encryption contracts. These projects have their own references and friend-assembly access, so their test warnings and internal contracts no longer ride through one aggregate test assembly.

## Decision

It is time to split tests by product/domain project instead of continuing to grow the aggregate project.

The desired end state is:

- `OfficeIMO.Word.Tests` for core Word and Word conversion contracts. This project exists now and should be the target for new core Word and Word PDF conversion tests.
- `OfficeIMO.Excel.Tests` for Excel, Excel image export, Excel PDF, and Excel compatibility contracts. This project exists now and should be the target for new Excel tests.
- `OfficeIMO.Pdf.Tests` for native PDF, PDF compliance/readback, visual-quality, raster baseline, and PDF conversion scenario contracts. This project exists now and should be the target for new PDF tests.
- `OfficeIMO.Markdown.Tests` for pure Markdown parsing, rendering, CommonMark/GFM conformance, Markdown HTML conversion, source-map/native behavior, transcript rendering, golden fixtures, and Markdown conversion contracts. This project exists now and should be the target for new Markdown tests.
- `OfficeIMO.Visio.Tests` for Visio document, stencil, diagram, export, validation, and visual baseline contracts. This project exists now and should be the target for new Visio tests.
- `OfficeIMO.Rtf.Tests` for native RTF, Word RTF conversion, RTF Markdown, RTF PDF, lossless editor, tokenizer, syntax, and golden corpus contracts. This project exists now and should be the target for new RTF tests.
- `OfficeIMO.Html.Tests` for shared HTML policy, HTML ingestion, HTML PDF, and Office-to-HTML bridge contracts. This project exists now and should be the target for new HTML tests.
- `OfficeIMO.Reader.Tests` for unified reader, modular reader, packaging, and golden fixture contracts. This project exists now and should be the target for new Reader tests.
- `OfficeIMO.Drawing.Tests` for Drawing primitives, raster/SVG rendering, image composition, sparkline rendering, shape presets, and Drawing architecture guardrails. This project exists now and should be the target for new Drawing tests.
- `OfficeIMO.Markup.Tests` for Markup parsing, emitters, and Word/Excel/PowerPoint export contracts. This project exists now and should be the target for new Markup tests.
- `OfficeIMO.GoogleWorkspace.Tests` for Google Workspace credentials, diagnostics, and Google Docs/Google Sheets transport-boundary contracts. This project exists now and should be the target for new Google Workspace tests.
- `OfficeIMO.Shared.Tests` for repo-wide contracts that intentionally span products, such as dependency guardrails, workflow security checks, shared conversion option contracts, font resolution, path behavior, and cross-application encryption.
- `OfficeIMO.TestAssets` for shared test fixtures and helper sources only. It is not a test project.
- Small integration or workflow projects only when a test intentionally crosses several domains.

Do not split tests only by folder size. Split when the test project can own a real contract, build a smaller dependency graph, and run independently in CI.

## CI Direction

The Ubuntu test lane runs named partitions in a bounded matrix. This keeps the existing contract coverage but avoids one long serial job that can run close to the hosted-runner timeout.

The current partitions are:

- `markdown-large`
- `markdown-suite`
- `pdf-visual-inspector`
- `pdf-core`
- `excel-image-charts`
- `excel-legacy-reader`
- `excel-core-named`
- `word-rtf-html`
- `office-formats`
- `other-projects`

Word, Excel, RTF, HTML, Reader, PDF, Markdown, Drawing, Markup, Google Workspace, and shared partitions run `OfficeIMO.Word.Tests`, `OfficeIMO.Excel.Tests`, `OfficeIMO.Rtf.Tests`, `OfficeIMO.Html.Tests`, `OfficeIMO.Reader.Tests`, `OfficeIMO.Pdf.Tests`, `OfficeIMO.Markdown.Tests`, `OfficeIMO.Drawing.Tests`, `OfficeIMO.Markup.Tests`, `OfficeIMO.GoogleWorkspace.Tests`, and `OfficeIMO.Shared.Tests` directly. The `office-formats` partition runs PowerPoint, Visio, Project, Access, Publisher, OneNote, OpenDocument, iWork, XPS, DjVu, and Reader tests. The `other-projects` partition runs the remaining projects, such as Drawing, Google Workspace, Markup, Shared, CSV, Verify, and MarkdownRenderer WPF. The `markdown-large` partition also runs the Word/Markdown round-trip tests from `OfficeIMO.Word.Tests`, because those tests exercise Word document conversion behavior even though their class names are Markdown-oriented.

Keep `max-parallel` bounded so the workflow improves wall-clock time without flooding the organization with too many simultaneous jobs.

Coverage is not collected in the PR matrix. Data-heavy Markdown and PDF tests become much slower under coverage instrumentation, so coverage should move to a separate scheduled or manually dispatched lane if the project needs it.

For test jobs, prefer building the test project for the target framework instead of rebuilding the whole solution. The cross-platform build job already proves the solution build. Test jobs should prove test contracts and keep their dependency graph as small as practical.

## Warning Policy

Production projects keep warnings as errors.

Some moved test projects carry scoped transitional suppressions for existing nullable, platform/framework analyzer, and xUnit style analyzer warnings so the real project split can continue without reintroducing annotation spam. New Word, Excel, PowerPoint, Visio, RTF, HTML, Reader, PDF, Markdown, Drawing, Markup, Google Workspace, and Shared tests should avoid adding new nullable debt, and follow-up cleanup should remove suppressions as the moved tests are made nullable-clean.

New domain test projects should start clean:

- Nullable enabled.
- No blanket nullable `NoWarn`.
- Warnings fixed when they point to unclear test setup or real null contracts.
- Intentional null inputs expressed with nullable types, null-forgiving operators, or focused helper methods where the test contract requires them.

Example projects are executable documentation. Prefer fixing example warnings over suppressing them, because users copy those files as usage guidance.

## Useful Local Commands

Restore and build the shared contract test project:

```powershell
dotnet restore Sources/OfficeIMO.Shared.Tests/OfficeIMO.Shared.Tests.csproj
dotnet build Sources/OfficeIMO.Shared.Tests/OfficeIMO.Shared.Tests.csproj --configuration Release --framework net10.0 --no-restore
```

Restore and build the Word test project:

```powershell
dotnet restore Sources/OfficeIMO.Word.Tests/OfficeIMO.Word.Tests.csproj
dotnet build Sources/OfficeIMO.Word.Tests/OfficeIMO.Word.Tests.csproj --configuration Release --framework net10.0 --no-restore
```

Restore and build the Excel test project:

```powershell
dotnet restore Sources/OfficeIMO.Excel.Tests/OfficeIMO.Excel.Tests.csproj
dotnet build Sources/OfficeIMO.Excel.Tests/OfficeIMO.Excel.Tests.csproj --configuration Release --framework net10.0 --no-restore
```

Restore and build the Visio test project:

```powershell
dotnet restore Sources/OfficeIMO.Visio.Tests/OfficeIMO.Visio.Tests.csproj
dotnet build Sources/OfficeIMO.Visio.Tests/OfficeIMO.Visio.Tests.csproj --configuration Release --framework net10.0 --no-restore
```

Restore and build the RTF test project:

```powershell
dotnet restore Sources/OfficeIMO.Rtf.Tests/OfficeIMO.Rtf.Tests.csproj
dotnet build Sources/OfficeIMO.Rtf.Tests/OfficeIMO.Rtf.Tests.csproj --configuration Release --framework net10.0 --no-restore
```

Restore and build the HTML test project:

```powershell
dotnet restore Sources/OfficeIMO.Html.Tests/OfficeIMO.Html.Tests.csproj
dotnet build Sources/OfficeIMO.Html.Tests/OfficeIMO.Html.Tests.csproj --configuration Release --framework net10.0 --no-restore
```

Restore and build the Reader test project:

```powershell
dotnet restore Sources/OfficeIMO.Reader.Tests/OfficeIMO.Reader.Tests.csproj
dotnet build Sources/OfficeIMO.Reader.Tests/OfficeIMO.Reader.Tests.csproj --configuration Release --framework net10.0 --no-restore
```

Restore and build the PDF test project:

```powershell
dotnet restore Sources/OfficeIMO.Pdf.Tests/OfficeIMO.Pdf.Tests.csproj
dotnet build Sources/OfficeIMO.Pdf.Tests/OfficeIMO.Pdf.Tests.csproj --configuration Release --framework net10.0 --no-restore
```

Restore and build the Markdown test project:

```powershell
dotnet restore Sources/OfficeIMO.Markdown.Tests/OfficeIMO.Markdown.Tests.csproj
dotnet build Sources/OfficeIMO.Markdown.Tests/OfficeIMO.Markdown.Tests.csproj --configuration Release --framework net10.0 --no-restore
```

Restore and build the Drawing test project:

```powershell
dotnet restore Sources/OfficeIMO.Drawing.Tests/OfficeIMO.Drawing.Tests.csproj
dotnet build Sources/OfficeIMO.Drawing.Tests/OfficeIMO.Drawing.Tests.csproj --configuration Release --framework net10.0 --no-restore
```

Restore and build the Markup test project:

```powershell
dotnet restore Sources/OfficeIMO.Markup.Tests/OfficeIMO.Markup.Tests.csproj
dotnet build Sources/OfficeIMO.Markup.Tests/OfficeIMO.Markup.Tests.csproj --configuration Release --framework net10.0 --no-restore
```

Restore and build the Google Workspace test project:

```powershell
dotnet restore Sources/OfficeIMO.GoogleWorkspace.Tests/OfficeIMO.GoogleWorkspace.Tests.csproj
dotnet build Sources/OfficeIMO.GoogleWorkspace.Tests/OfficeIMO.GoogleWorkspace.Tests.csproj --configuration Release --framework net10.0 --no-restore
```

Run a focused Excel partition locally:

```powershell
dotnet test Sources/OfficeIMO.Excel.Tests/OfficeIMO.Excel.Tests.csproj --configuration Release --framework net10.0 --filter "FullyQualifiedName~OfficeIMO.Tests.ExcelImageExport" --logger "console;verbosity=minimal"
```

Run the dedicated Excel image visual smoke gate:

```powershell
./Build/Test-ExcelImageVisualGate.ps1 -Configuration Release -Framework net10.0 -Suite Smoke
```
