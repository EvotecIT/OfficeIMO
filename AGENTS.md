# OfficeIMO

.NET document engines without Office installed: Word, Excel, PowerPoint, PDF,
Markdown, HTML, Visio, Project, Access, OpenDocument, iWork, email and many
more formats, plus readers, converters, the OfficeIMO.Tool CLI/MCP server,
OfficeIMO Studio and the PSWriteOffice PowerShell module.

## Layout

- `Sources/`: every project, side by side. `Sources/OfficeIMO.<Format>/` is one
  engine or converter (`OfficeIMO.Word`, `OfficeIMO.Word.Pdf`, `OfficeIMO.Reader.*`,
  ...), with `<Project>.Tests/`, `.Benchmarks/`, `.Verification/` and `.AotSmoke/`
  siblings. `Sources/OfficeIMO/` is the cross-format converter and batch package
  (tests in `Sources/OfficeIMO.Tests/`); `Sources/TestSupport/` and
  `Sources/Benchmarks/` hold shared test and benchmark code.
- `OfficeIMO.slnx` is the full solution; `Build/Solutions/OfficeIMO.<Area>.slnf` filters scope
  it to one area (Word, Excel, Pdf, Html, Studio, PowerShell, Benchmarks, ...).
- `PowerShell/PSWriteOffice/`: the module (C# cmdlets in `Sources/`, Pester
  tests, `Docs/`). It references the engines in this checkout.
- `Sources/OfficeIMO.Studio*/`: desktop Studio (Avalonia, Windows and Linux).
  `Apple/`: the native Mac, iPad and iPhone apps (Swift package).
- `Sources/OfficeIMO.Tool/`: CLI and MCP server. `.agents/plugins/officeimo-document-tools/`:
  the agent plugin that ships it.
- `Website/`: officeimo.com (PowerForge site pipeline, `Website/build.ps1`),
  with `Website/Apps/` for the browser-local WebAssembly tools.
- `Build/`: build, release, generators, evidence and verification scripts.
- `Docs/`: guides, design docs, support matrices and the roadmap (`ROADMAP.md`,
  `Roadmap/`).
- `Sources/OfficeIMO.Html.Pdf.Workbench/`: Blazor workbench with its own `AGENTS.md`.

## Build and test

Builds use the SDK pinned in `global.json` (10.0.100, latest feature roll-forward)
and PSPublishModule 3.0.208 or later. Engines target `netstandard2.0` and
`net10.0`, plus `net472` on Windows; test projects (xUnit) target `net10.0`,
some also `net472` on Windows. The full solution is very large:
build and test the area you changed.

```powershell
dotnet build Build/Solutions/OfficeIMO.Word.slnf -c Release
dotnet test Sources/OfficeIMO.Word.Tests/OfficeIMO.Word.Tests.csproj -c Release -f net10.0 --filter "Category!=Performance"
dotnet test Sources/OfficeIMO.Pdf.Tests/OfficeIMO.Pdf.Tests.csproj -c Release -f net10.0
./Build/Build-Module.ps1 -IncludePackages:$false                          # unsigned PSWriteOffice build
./Build/Build-Module.ps1 -RunMode Documentation -IncludePackages:$false   # regenerate cmdlet docs
cd PowerShell/PSWriteOffice; ./PSWriteOffice.Tests.ps1                    # module Pester tests
./Build/Build-Release.ps1                                                 # packages + module, unsigned
./Website/build.ps1 -Serve                                                # website
```

Before building the Apple apps in Xcode, run `./Build/Studio/Apple/Build-StudioEngine.ps1`
(macOS). It builds the engine XCFramework from this checkout, which is never
committed, and skips the build while the engine sources are unchanged.

`./Build/Build-Release.ps1 -RunMode Publish -SignModule:$true` signs and
publishes NuGet, PowerShell Gallery and the GitHub release. Release only.
`Build/project.build.json` owns package selection and version bindings;
`OfficeIMO.Word` is the version anchor. `Docs/building-and-releasing.md` covers
PDF gates, documentation examples and recovery.

## Generated files

Edit the source, then regenerate. Never hand-edit the output.

- `*OpenXmlValueTypes.Generated.cs`: `Build/Generate-*OpenXmlValueTypes.ps1`.
- README example blocks in `README.md`, the Word, Excel and PDF READMEs and
  `Docs/officeimo.pdf-guide.md`: from `Build/DocumentationExamples`, synced with
  `powerforge docs sync --config Build/docs-sync.json --apply`.
- The package list in `Docs/officeimo.package-catalog.md`: from each project's `Description`, with
  `dotnet run --project Build/CompatibilityCatalog -c Release`. Package details go in the package README.
- `Docs/Compatibility/generated/corpus-evidence.*`: run `./Build/CorpusEvidence/Build-CorpusEvidence.ps1`
  after adding, changing or removing a file in a test corpus with a manifest. CI fails while it is stale.
- `PowerShell/PSWriteOffice/Docs/*.md` and external help: from cmdlet XML
  comments via the Documentation run mode above.
- `PowerShell/PSWriteOffice/WebsiteArtifacts` and `PowerShell/PSWriteOffice/Docs/Generated`
  are old snapshots that the website doesn't read. Don't refresh them.
- The website build writes the PowerShell reference and guides (`Website/data/apidocs/powershell`,
  `Website/content/docs/pswriteoffice`; edit `PowerShell/PSWriteOffice/Website/content/project-docs/docs`)
  and the package, capability, conversion route, command-line, release and statistics data in
  `Website/data`. Git ignores those files (`Docs/officeimo.website.md`, "Editing guidance").
  A release must not need a website change: `./Website/scripts/Test-NextRelease.ps1` checks that.
- Benchmark comparisons and compared libraries are one JSON file each in
  `Build/Benchmarks/Comparisons` and `Build/Benchmarks/Libraries`. Edit those and run
  `./Build/Build-BenchmarkData.ps1`, which checks them and builds the ignored declarations,
  evidence catalog and page words. The runner and the merge write `Build/Benchmarks/Runs`
  (`Build/LibraryComparisonBenchmarks.md`).
- `Website/data/format_map.json` and format map clips: `./Build/Record-FormatMap.ps1`
  (see `Docs/officeimo.format-map-media.md`). Don't commit clips or frames.
- Agent plugin compatibility manifests: from `plugin.json` and `mcp.json` with
  PowerForge `agent-plugin sync`. The `agent-plugin` branch is generated by the
  release workflow; never edit it.

## Documentation

- READMEs (root and per package) are user-facing: what it does, how to install
  it (latest NuGet version), its public API. `MIGRATION.md` is a short index
  into `Docs/Migration/` that changes only when a new version is added; upgrade
  notes for a change never go there. No other changelog or release-history files.
- Release notes are data (`Build/Changes/README.md`). Every PR with a
  user-visible change adds `Build/Changes/unreleased/<short-name>.json`. A
  breaking change also adds an entry to `Build/ApiMap/<major.minor>/<area>.json`
  and lists it under `breaking`, then regenerates the upgrade guide with
  `./Build/ApiMap/New-MigrationGuide.ps1 -Version <major.minor>`. Check with
  `./Build/Changes/Update-Changelog.ps1` and
  `./Build/Changes/Test-PullRequestChanges.ps1 -Base origin/master`. Changing
  `PublicAPI.*.txt` without a change file fails CI; internal-only API changes
  take the `no-changelog` label. Never hand-edit `MIGRATION.md` for a change,
  `Docs/Migration/`, the changelog pages or GitHub release notes; the release
  folds `unreleased/`.
- `Docs/Roadmap/<area>.md` is the single product backlog, open work only: one
  short `- **Name**: text` line per item in the area's file. Add new items there,
  not to the index `Docs/ROADMAP.md`, which changes only when an area does. Don't
  create other backlogs or gap plans; remove delivered items once their contract
  is in the owning package or support matrix. The files also make
  officeimo.com/roadmap; check them with
  `./Website/scripts/Build-Roadmap.ps1 -ListAnchors`.
- Document the current contract through measured workloads, not competitor
  parity or PR progress. Keep coverage and limits in the support matrices.
- Studio capability changes update `Website/data/studio_features.json` (per
  platform; available only where it works) and pass
  `Website/scripts/Test-StudioFeatureMatrix.ps1`. MCP tool or skill changes update
  `Website/data/agent_integrations.json` and pass `Website/scripts/Test-AgentIntegrations.ps1`.

## Conventions

- Warnings are errors, nullable is on. Follow `.editorconfig`.
- Keep hosts thin: Studio, the website, cmdlets, MCP tools and demos call engine
  APIs; reusable behaviour lives in the engine.
- One public entry point per capability. Don't add a second method, options
  class or cmdlet next to an existing one for the same job (a "simple" or
  "structured" variant, an options class that wraps another); extend the
  existing one with optional parameters or options. When you find such a pair,
  keep the better implementation under the plainest name and remove the other.
- No new external runtime dependencies without an explicit decision. Comparison
  libraries stay in benchmark projects and opt-in runners, outside the normal
  solution when their dependencies or licences would affect restore.
- Don't copy, port or adapt code from other projects. Third-party data that ships
  in a package goes in `Build/third-party-material.json`, with its license texts
  packed and a section in the package's `THIRD-PARTY-NOTICES.md`;
  `python Build/validate_third_party_notices.py` must pass. See "Third-party
  material and package licenses" in `Docs/building-and-releasing.md`.
- Studio and OfficeIMO.Workflows convert in process. LibreOffice and Pandoc
  references in fixtures, benchmarks or verification scripts are independent
  validation, not runtime requirements; don't carry them into Studio
  prerequisites, packaging or feature gating.
- Studio interface text is translated into every shipped language in the same
  change, for both the desktop `StudioStrings.<language>.resx` files and the
  Apple String Catalogs. Use the `Build/Studio/*-StudioTranslations.ps1` scripts;
  `Build/Studio/Test-StudioTranslations.ps1` must pass.
- PSWriteOffice cmdlets stay thin. Engine contract changes include the
  PowerShell workflows. The module supports Windows PowerShell 5.1 and 7.
- Commit titles are plain sentences describing the change:
  `Keep content file associations when editing attachments in tagged PDFs`.

## Product boundaries

- **Project** (`Docs/Roadmap/project.md`, `Sources/OfficeIMO.Project/SUPPORT.md`):
  one typed model, thin fluent wrappers, explicit scheduling, separate
  native-generation codecs, operation-level preservation and conversion reports.
- **Access** (`Docs/officeimo.access-design.md`): one typed `AccessDocument`,
  generation-specific native codecs, strict loss policy by default, optional
  DbaClientX execution. Qualify reading, preservation, editing, native creation,
  conversion and execution separately. Keep VBA, macros and modules inert: never
  enable trusted locations or execute startup code during validation.
- For both: don't replace native writing with XML/text export, template-free
  creation with seed-file patching, or independent-producer proof with
  self-round-trip tests. A missing oracle or fixture is an open gap, not a pass.
- **HTML engine** (`Docs/officeimo.html-engine-design.md`): AngleSharp and Jint
  are the parser and scripting providers; improve them upstream rather than
  replacing them. Keep `net472` while PowerShell 5.1 needs it. Breaking API
  cleanup is acceptable when consumers are migrated. `feature/html-engine` holds
  the parked scripted runtime: don't merge or rebase it into `master` or build
  new static work on it.

## Tests and benchmarks

- Before adding or changing tests, apply the shared [test-audit authoring gate](~/.codex/skills/test-audit/SKILL.md#authoring-gate) and [contract-focused proof guidance](~/.codex/skills/contract-focused-tests/SKILL.md). Resolve these paths against `CODEX_HOME` when configured.

- Don't write tests that pin human-written prose (README, roadmap, migration).
  Test Markdown as a format; check generated docs against their generator.
- Tag measurement-only tests `[Trait("Category", "Performance")]`. CI excludes
  them; timing, allocation and memory budgets run only in opt-in evidence runs.
  Add a comparison lane only when every implementation does equivalent, validated work.
- Live and interop tests are opt-in through environment switches, for example
  `OFFICEIMO_RUN_GOOGLE_WORKSPACE_LIVE`, `OFFICEIMO_RUN_LEGACY_DOC_COM_VALIDATION`
  (and the PPT, XLS and Word layout COM variants) and `OFFICEIMO_RUN_VBA_SIP_INTEROP`.
  They need Google credentials or installed Microsoft Office.
- Many `Build/Test-*.ps1` gates need external tools (LibreOffice, Microsoft
  Office, veraPDF, ffmpeg, Tesseract) or Windows. Run them only when the task
  needs that evidence.
- `Build/OfficeLook` writes captioned files for features whose look Office decides (charts, pivots, shapes,
  watermarks, transitions and so on). Run it after changing how such a feature is written, add a page for a new
  one, and compare the pages in real Office (`Build/OfficeLook/README.md`). Don't commit the files.
- Keep bulky corpus output, clips and frames outside the repository.

## Agent plugin and MCP Registry

- The plugin versions with the OfficeIMO.Tool package; any bundle change, skills
  included, needs a patch release. Validate with PowerForge `agent-plugin validate
  --source .agents/plugins/officeimo-document-tools --project Sources/OfficeIMO.Tool/OfficeIMO.Tool.csproj`.
  `Build/validate_mcp_registry.py` checks `Sources/OfficeIMO.Tool/server.json`.

## Repository skills

Contributor skills in `.agents/skills`:

- `officeimo-build-release`: building, packaging and releasing OfficeIMO and PSWriteOffice.
- `officeimo-conversion-operator`: changing or validating conversion behaviour.
- `officeimo-studio-translations`: adding Studio languages and interface text.
- `officeimo-website-wasm`: officeimo.com browser tools and the WebAssembly engine.
- `pswritepdf-retirement`: moving PSWritePDF behaviour into OfficeIMO and PSWriteOffice.

The plugin's skills under `.agents/plugins/` are for users of the tools, not for
working on this repository.
