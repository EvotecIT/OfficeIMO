# Building OfficeIMO and PSWriteOffice

OfficeIMO contains the document engines and the PSWriteOffice PowerShell module.
The module source, tests, examples, and command documentation live in
[`PowerShell/PSWriteOffice`](../PowerShell/PSWriteOffice/README.MD).
Builds use the SDK selected by `global.json` and PSPublishModule 3.0.208 or newer, which generates the PSWriteOffice loader and packs and signs the per-platform `OfficeIMO.Tool` packages. Publishing a release needs 3.0.215 or newer, which also builds the stand-alone `officeimo` programs.

## Local validation

The PowerShell projects reference the OfficeIMO projects in this checkout. A
normal solution build and the PowerShell CI workflows therefore exercise engine
and cmdlet changes together.

For a local unsigned module build without packaging the complete NuGet family:

```powershell
./Build/Build-Module.ps1 -IncludePackages:$false
```

This produces the native module artifacts without installing the module. On
Windows, the module includes the PowerShell 7 and Windows PowerShell 5.1 assemblies.
Unix validation builds the PowerShell 7 assembly. A public module release is built
on Windows so both runtime payloads are present.

Regenerate command Markdown and external help through the native documentation
lane after editing cmdlet XML comments:

```powershell
./Build/Build-Module.ps1 -RunMode Documentation -IncludePackages:$false
```

This lane does not sign, package, publish, install, or advance release versions.

For the combined package and module build:

```powershell
./Build/Build-Release.ps1
```

Build mode does not publish or use signing keys. PowerForge stages the OfficeIMO
packages first, uses `OfficeIMO.Word` as the version anchor, and synchronizes
PSWriteOffice to that package version. The module uses the same versioned engine
source. `Build/project.build.json` owns package selection, version bindings,
and NuGet configuration.

## README examples

The Word, Excel and PDF README examples, and the PDF guide's opening examples, are
generated from the executable programs under `Build/DocumentationExamples`. Edit those source files, then refresh the marked
README blocks with PowerForge:

The standalone CLI comes from the `PowerForge.Build` .NET tool, separately from
the PSPublishModule PowerShell module. To use the same implementation as CI,
check out the PowerForge revision pinned in
`.github/workflows/documentation-examples.yml`, then run from its checkout:

```powershell
dotnet build PowerForge.Cli/PowerForge.Cli.csproj -c Release -f net10.0
```

From the OfficeIMO repository root, invoke that built CLI with
`dotnet <PowerForge checkout>/PowerForge.Cli/bin/Release/net10.0/PowerForge.Cli.dll`
followed by `docs sync --config Build/docs-sync.json`, adding `--apply` to refresh.
When using an installed CLI with this command, the equivalent calls are:

```powershell
powerforge docs sync --config Build/docs-sync.json --apply
powerforge docs sync --config Build/docs-sync.json
```

The check command returns a nonzero exit code when a block is stale. The
documentation examples workflow runs the same check and executes the programs
against their pinned published NuGet packages. Update
`OfficeIMODocumentationPackageVersion` in the example projects when qualifying a
new public version. Source synchronization and published-package compatibility
are checked separately.

To run an example locally from the repository root, use `dotnet run --project
Build/DocumentationExamples/Word/Word.csproj -c Release -f net10.0` or the matching
Excel or PDF project. The programs write their documents into the current
directory; the PDF program reopens each saved PDF and checks its key text, page
rotation, flattened form values and password, and that the rendered page is a PNG. From a scratch working directory, pass an absolute project path.

## PDF validation

The repository keeps the public contract, target frameworks, package dependency
shape, performance budgets, compliance proof, and rendered output under
separate gates:

```powershell
dotnet test Sources/OfficeIMO.Pdf.Tests/OfficeIMO.Pdf.Tests.csproj -c Release -f net10.0
dotnet test Sources/OfficeIMO.Pdf.Tests/OfficeIMO.Pdf.Tests.csproj -c Release -f net10.0
dotnet run --project Sources/OfficeIMO.Pdf.Benchmarks/OfficeIMO.Pdf.Benchmarks.csproj -c Release -f net10.0 -- --verify-budgets
dotnet run --project Sources/OfficeIMO.Pdf.Benchmarks/OfficeIMO.Pdf.Benchmarks.csproj -c Release -f net10.0 -- --verify-budgets
dotnet run --project Sources/OfficeIMO.Pdf.Benchmarks/OfficeIMO.Pdf.Benchmarks.csproj -c Release -f net10.0 -- --verify-timing-budgets
Build/Test-PdfQualityCorpus.ps1 -Configuration Release -Framework net10.0
Build/Test-RealWorldCorpusContract.ps1
Build/Export-PdfComplianceProof.ps1 -Configuration Release -Framework net10.0 -RequireValidators -VeraPdfPath <path-to-verapdf> -PdfUaValidatorPath <path-to-pdfua-validator> -MustangPath <path-to-mustang> -PdfXValidatorPath <path-to-pdfx-validator>
Build/Export-PdfVisualReviewGallery.ps1 -Configuration Release -Framework net10.0
```

The strict PDF quality scorecard runs every public inspection and semantic stage,
the complete mutation portfolio, managed rendering, and declared
compliance claim gating against hash-pinned Open Preservation Foundation and
veraPDF fixtures. `Test-RealWorldCorpusContract.ps1` checks the corpus runner
against local generated fixtures. The scheduled and manually dispatched Real-world
corpus evidence workflow (`.github/workflows/real-world-corpus-evidence.yml`)
applies the same deep PDF stages to a deterministic sample of a checksum-pinned
public GovDocs archive in isolated processes. Without `-RequireValidators`, the
compliance proof export can complete without external validators; pass `-RequireValidators` with `-VeraPdfPath`, and the PDF/UA,
Mustang and PDF/X validator paths for those profiles, when the run must produce
external compliance evidence. The opt-in PDF Performance Evidence workflow
uses a deterministic 60-page mixed corpus and checks cold and cached analysis,
SVG rendering, PNG rendering, output integrity, absolute allocation and heap
budgets and generous elapsed-time ceilings, and reports cached allocation savings
without gating them. Relative
cached speedup is opt-in through `--verify-timing-budgets` for controlled
benchmark hosts. Ordinary correctness CI runs the PDF tests without these
host-dependent performance budgets. The budget runner stays outside the normal
solution and can also be run directly with the commands above.

Pixel baselines are strict when the installed Poppler major/minor version
matches the recorded renderer. A different renderer version still runs semantic
and page-count checks in ordinary local runs. Required-rasterizer and CI visual
gates fail on a version mismatch; release investigations can deliberately opt
into a cross-version comparison.

## Third-party material and package licenses

OfficeIMO is MIT-licensed and written as its own code. Code from other projects
is not copied, ported or adapted into it, even under permissive licenses. The
manifest below records the exceptions: code contributed by its own author, and
the unmodified ISO Schematron stylesheets that OfficeIMO.Invoicing
runs for standards validation. Code that OfficeIMO's author wrote in another of their projects is
recorded as first-party. Third-party *data*
that a format needs, such as Unicode tables, Adobe font metrics, CMaps, ICC
profiles, schemas or hyphenation patterns, may ship when its license allows
redistribution and its notice ships with it.

`Build/third-party-material.json` is the single record of third-party code and
data in any NuGet package. Each entry names the package, the files it covers,
the source and revision, the SPDX license and the license texts to pack. To add
material:

1. Keep the upstream notice in the file or beside it, and add the license text
   under the package's `Licenses/` (or equivalent) folder.
2. Add an entry to the manifest.
3. Describe the material under a heading with the entry's title in the package's
   `THIRD-PARTY-NOTICES.md`, and pack that file and the license texts.
4. Run the check.

A package's `PackageLicenseExpression` is `MIT`, joined with `AND` to the license
of any third-party code it compiles. Data licenses go in the notices, not in the
expression: nuget.org only accepts OSI- or FSF-approved identifiers, so terms
such as `APAFML` or `CC-BY-SA-3.0` can't be expressed there, and a partial list
would be misleading.

```powershell
python Build/validate_third_party_notices.py
python Build/validate_third_party_notices.py package Artefacts/ProjectBuild
```

The first command checks the manifest against the sources, project files and
license expressions; CI runs it on every pull request. It also flags source
comments that say code was adapted, ported or vendored from elsewhere, or that
carry a third-party copyright, when no entry covers the file. The second checks
built packages: license expression, notices file and the content of every
license text. `Build/Build-Project.ps1` runs it after a package build, and
`Build/Build-Release.ps1 -RunMode Publish` runs the source check before it
builds or publishes anything.

## Coordinated publication

Publication uses the local credential files configured in
`Build/project.build.json` and the module build configuration. Manifest and
unsigned build modes do not read these files; the shared publisher resolves
them during publication.

PowerForge generates both packaged loaders and the source development
bootstrapper. Development imports prefer Debug, then Release;
`PSWRITEOFFICE_DEVELOPMENT_CONFIGURATION` selects a configuration explicitly.
The build synchronizes the compiled module's project version with the manifest
and derives command exports and help from the binary and XML comments.

Run the packed OneNote, Notebook, and OPML consumers with PowerShell 7.6 or later.

```powershell
pwsh -File ./Build/Test-DocumentPackageConsumers.ps1 -WorkPath <scratch-directory>
```

The script packs the candidate libraries into a local feed, restores consumers
without project references into a fresh NuGet cache, and runs them on .NET 10 and, on Windows, .NET Framework 4.7.2. The source mapping binds the
tested OfficeIMO package graph to the candidate feed. Use the printed evidence
directory to inspect the packages and restore results, then remove it.

Before publishing, build [Verify.OfficeIMO](https://github.com/VerifyTests/Verify.OfficeIMO)
against the candidate packages. It references most OfficeIMO packages and is a
public consumer of their API, so a break there means a break for other
applications too. Build the unsigned packages with `./Build/Build-Release.ps1`
and clone Verify.OfficeIMO outside this repository. In the clone's
`src/nuget.config`, add the package output folder as a source, map
`OfficeIMO.*` to it with package source mapping, map `*` to nuget.org so the
other dependencies still restore, and set
`signatureValidationMode` to `accept`, because the candidates are unsigned. Set
every `OfficeIMO.*` version in its `src/Directory.Packages.props` to the
candidate version. Point `NUGET_PACKAGES` at a new empty folder for the run, so
NuGet can't reuse an earlier build of the same version, and run
`dotnet test src/Verify.OfficeIMO.slnx` from the clone's root. The clone's `global.json` selects its own
SDK, which can be newer than the one OfficeIMO pins, so install that SDK first. A compile error or a missing member is
a release blocker unless the release notes and the upgrade guide already describe
that break. Changed snapshots are expected when rendering improves and are not
a blocker. Delete the clone and the package folder afterwards.

After the candidate has passed its required tests and reviews, an authorized
release operator runs:

```powershell
./Build/Build-Release.ps1 -RunMode Publish -SignModule:$true
```

PowerForge owns package and module construction, signing, artifact selection,
credentials, and publication. The configured order is NuGet, PowerShell Gallery,
then GitHub. NuGet packages and PSWriteOffice share the resolved three-part public
version. The module ZIP joins the package assets in the same
`OfficeIMO-v<version>` GitHub release. The website is
deployed when the release commit reaches `master`: it changes `Build/Changes`, and
the packages are already public by then. The
`Publish agent plugin` workflow then waits for NuGet and publishes the agent
plugin and the MCP Registry entry. This can take an hour; if it fails, it opens an
issue with the command that runs it again. See
[Agent plugin distribution](officeimo.agent-distribution.md#release-contract).

The stand-alone `officeimo` programs are published by PowerForge from
`Build/Tool/powerforge.native.json`. After the libraries, the release computer
builds and signs the Windows programs with `Build/Tool/Publish-NativeTool.ps1` and adds
them to the release. The `Native command line` workflow then builds the Linux programs,
tries all four on their own platforms and adds the Linux ones, with the checksums last.
If either part fails, run `./Build/Tool/Publish-NativeTool.ps1 -Tag OfficeIMO-v<version>`
again. `./Build/Tool/Publish-NativeTool.ps1 -SkipSigning -Runtime win-x64` builds and tries
an unsigned archive locally and publishes nothing.

Before building, Publish validates the change files in `Build/Changes`. After
the publisher reports the published GitHub release, it folds the unreleased
changes into `Build/Changes/<version>.json` for the version the publisher
resolved, and replaces that release's notes with the changelog, written to
`Artefacts/ReleaseNotes/OfficeIMO-v<version>.md`. Commit the changed
`Build/Changes` files with the release; pushing them to `master` redeploys the
website changelog. [`Build/Changes/README.md`](../Build/Changes/README.md)
describes the files.

Last, the script releases Studio for Windows and Linux from the same commit. A Studio
problem doesn't undo the library release; the script prints the command that
continues it. [Studio distribution](../Build/Studio/README.md) describes the steps
and the one-time setup.

`Build/Build-Project.ps1 -PublishNuget:$true` and its `PublishGitHub` option delegate
to the coordinated release. They no longer publish a separate engine-only release.
Unsigned builds and module-only builds cannot enter Publish mode.

A package that another package replaced stays on nuget.org with its last version. After
the release that drops it is published, open the package on nuget.org, choose
**Manage package** > **Deprecation**, select all versions, mark them as legacy and name
the alternate package. Release 4.1 drops one package:

| Package | Last version | Alternate package |
| --- | --- | --- |
| `OfficeIMO.Workflows.IWork` | 4.0.1 | `OfficeIMO.Workflows` |

Registries do not share a transaction. If publication stops after a destination
has completed, inspect the failure and resume the native checkpoint:

```powershell
./Build/Build-Release.ps1 -RunMode Publish -SignModule:$true -ResumeIncompleteRelease
```

Retain the source candidate and the PowerForge checkpoint until release verification
finishes. Verify the actual NuGet packages, downloaded PSGallery module, GitHub
assets, and deployed website before treating delivery as complete.

## JavaScript npm delivery

`Publish npm package` delivers `@evotecit/officeimo` after `Test .NET Libraries`
succeeds for a push to `master` in this repository. The workflow checks out that
exact qualified commit. It compares the package inputs with the source tag of
the highest stable version actually published to npm. Changes to TypeScript
sources, bundles, package metadata, package documentation, build scripts or the
npm release workflow qualify. Merges containing only .NET or JavaScript tests
are skipped when no unreleased package-input changes remain.
A pending version reservation is not treated as a published baseline. Missing
source tags or diverged history stop the release rather than silently skipping
changes. The path-gate contracts run in the browser-export CI lane.

The shared PowerForge `npm-release-version` action selects the next free patch
and reserves its `npm-v<version>` tag without committing to `master`. Reruns reuse
the reservation, and newer reserved source prevents an older upload from
becoming latest. npm versions are independent of NuGet/PSWriteOffice versions;
the native publisher does not stamp the npm manifests. Major and minor releases
use the manual workflow's exact `version` input. A manifest minimum that raises
the major or minor line stops automatic publication until that manual release.

The package job compiles TypeScript, checks the committed bundles, runs the
JavaScript contracts and qualifies an isolated archive consumer. It also builds
the small `OfficeIMO.JavaScript.Assets` NuGet package locally and compares every
embedded runtime bundle with the npm bundle bytes. This unsigned local package
is an integrity check, not a public .NET release or signing requirement.
`Get-NpmReleaseVersion.ps1` remains available for operators checking a signed
native-release package; its signature verification is unchanged.

The shared PowerForge publisher receives the exact qualified archive, its
SHA256 and the successful quality run. It publishes with lifecycle scripts
disabled and verifies registry identity, SHA512 integrity and public-source
provenance. GitHub's OIDC source identity must match the qualified commit. If a
newer merge advances that identity, the older upload stops; the newer commit's
successful quality run can deliver the cumulative package changes.

### Owner setup and first publication

The package owner creates the `npm-release` GitHub environment with a custom
deployment policy allowing exactly one **branch**, `master`. Do not add tag
policies or wildcard patterns. The shared publisher verifies this policy.
Agents do not create the environment or its credentials.

For the first publication, the owner creates a short-lived npm granular token
with permission to create/publish `@evotecit/officeimo` in the `@evotecit` scope,
package-write permission and bypass 2FA for unattended publishing. Store its
value only as the **environment secret** `NPM_BOOTSTRAP_TOKEN` in `npm-release`;
there is no repository-level copy. Do not put the value in workflow inputs,
commands, issues or chat. Automatic runs skip an unpublished package and reserve
no version, so they cannot create a release environment or attempt OIDC bootstrap.

After this workflow PR is merged and `master` quality has succeeded for the
current source, dispatch on `master`:

```powershell
gh workflow run npm-release.yml --repo EvotecIT/OfficeIMO --ref master `
  -f publish=true -f bootstrap=true -f quality-run-id=<successful-master-run-id>
```

The optional `version` input selects an explicit three-part version; otherwise
the shared action uses the manifest minimum for the initial publication and the
next free patch thereafter. A manual dispatch with `publish=false` performs the
normal qualified dry run. Bootstrap requires `publish=true` and an authenticated
registry lookup confirming the package does not exist.

After verifying the public version, archive integrity and a clean installed
consumer, the owner configures npm Trusted Publishing for organization
`EvotecIT`, repository `OfficeIMO`, calling workflow **`npm-release.yml`** and
environment **`npm-release`**. Register the calling workflow, not the shared
`powerforge-npm-publish.yml`. Remove the bootstrap environment secret after the
trust configuration is ready. Ordinary qualifying merges then publish through
OIDC with `bootstrap=false`. A direct .NET/Gallery/GitHub release remains a
separate operation and does not trigger or gate npm delivery.

The shared [npm publication guide](https://github.com/EvotecIT/PSPublishModule/blob/main/Docs/PowerForge.NpmPublishing.md)
owns credential setup and registry recovery. If an upload succeeds but readback
fails, inspect the public version and provenance before retrying; immutable
versions are never replaced with another archive.

## Website documentation

A release needs no website change. The site build creates everything that depends on
a version from this checkout: the PowerShell command reference, guides and command
catalog, the release notes, the package data, and the version in the agent install
commands. Git ignores that output.

Keep `/api/powershell/`, `/docs/pswriteoffice/`, and `/powershell/` as the public
routes. Edit the cmdlet help and the guides in
`PowerShell/PSWriteOffice/Website/content/project-docs/docs`. In a fresh checkout,
`./Website/scripts/Sync-PSWriteOfficeApiDocs.ps1 -GuidesOnly` writes the guides in
seconds; without the switch the script also builds the module for the command
reference.

`./Website/scripts/Test-NextRelease.ps1` raises the version and folds the release
notes in a temporary copy, then runs the website checks that depend on them. Pull
requests that change the website or the release scripts run it.

`PowerShell/PSWriteOffice/WebsiteArtifacts` and `Docs/Generated` are snapshots of
the 3.6.2 module. The website does not read them, and a release does not refresh them.

`Website/scripts/Build-ApiCrossLinks.ps1` writes `Website/data/api_links.json` and
`Website/data/apidocs/related/` during the site build. Git ignores them.
