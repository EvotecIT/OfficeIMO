# Studio distribution

PowerForge owns Studio publishing, signing, checksums, portable archives, the generated Windows MSI and Debian package. Repository-local files contain only OfficeIMO product identity and target choices.

## Scoop manifest

Publishing a stable `Studio-v<version>` release triggers **Prepare Studio WinGet and Scoop manifests**. Run it manually with the same tag to recover a missed event. The read-only job verifies GitHub digests for six Windows assets and checks both MSI signatures and timestamps. Download the `studio-catalogs-<tag>` artifact for the three WinGet manifests and `officeimo-studio.json`. This job has no publishing credentials. Track [Scoop Extras #19317](https://github.com/ScoopInstaller/Extras/issues/19317) before submitting a manifest.

Local Scoop preparation requires stable PowerForge.Build 3.0.191 or later. The preview pins 3.0.211.

`Prepare-StudioScoop.ps1` delegates manifest generation to `powerforge release prepare-scoop`. Download `windows-release-manifest.json`, `windows-SHA256SUMS.txt`, and both Windows portable ZIPs from the selected public `Studio-v<version>` release into one directory, then run:

```powershell
./Build/Studio/Prepare-StudioScoop.ps1 -AssetRoot ./Artifacts/Studio/Downloads -OutputPath ./Artifacts/Studio/Scoop
```

PowerForge checks the manifest and archives against the release checksums, verifies `OfficeIMO.Studio.exe` is present, and writes `officeimo-studio.json` into a new output directory. The manifest selects native x64 or Arm64 archives and creates a Start menu shortcut. Studio data stays in its user profile directory across Scoop updates and ordinary uninstall.

Update detection filters stable `Studio-v<version>` releases before extracting the version, so library and tool releases in this repository do not become Studio updates. Scoop's `checkver` and `autoupdate` tools maintain the download URLs and hashes. Manifest preparation does not rebuild or sign Studio, reserve a release version, publish a bucket, or submit a package request.

## Build and release

Studio restores package versions from the project files without checked-in package locks. Normal development and release builds use the same restore policy, so SDK servicing updates do not require a lock refresh across the referenced libraries. NuGetAudit remains enabled; dependency updates are reviewed through the normal pull-request checks.

`global.json` selects the latest installed stable .NET 10 feature band, with a `10.0.100` floor. CI reads that policy through `actions/setup-dotnet`; website jobs pass `10.0.x` to the shared PowerForge workflow. Release checksums and signatures apply to the resulting artifacts. Rebuilding on a different SDK can produce different bytes.

CI checks the configured four-runtime, self-contained, single-file, ReadyToRun restore graph on Windows and Ubuntu. Avalonia's separate telemetry build package is excluded from Studio.

```powershell
./Build/Studio/Build-Studio.ps1 -Validate
./Build/Studio/Build-Studio.ps1 -Plan
./Build/Studio/Build-Studio.ps1 -Target Studio.Windows -Runtime win-x64
./Build/Studio/Build-Studio.ps1 -Target Studio.Linux -Runtime linux-x64
./Build/Studio/Build-StudioWindowsRelease.ps1 -Validate
./Build/Studio/Build-StudioWindowsRelease.ps1 -Plan
./Build/Studio/Build-StudioLinuxRelease.ps1 -Validate
./Build/Studio/Build-StudioLinuxRelease.ps1 -Plan
```

Studio for Windows includes Tesseract, so text recognition needs no separate install. [`Tesseract/Build-StudioTesseract.ps1`](Tesseract/Build-StudioTesseract.ps1) builds it on Windows from the sources pinned by one vcpkg commit, without its network and archive readers, and adds English and page-direction data with pinned checksums. The build scripts run it before packaging and reuse the result while the recipe is unchanged; it needs Git, the Windows SDK and the Visual Studio C++ build tools, with the ARM64 tools for `win-arm64`. The output under `Artifacts/Studio/Tesseract` is not committed. `tesseract/licenses` and `tesseract/runtime.json` in the package list the license and version of every linked library. To update, change the vcpkg commit in the script, rebuild, and check recognition on both architectures. The Debian package depends on the distribution's `tesseract-ocr` instead; the Linux archives use an installed Tesseract.

Always pair a target with its compatible runtime when narrowing the release matrix. Do not use `-SkipBuild`: each runtime needs its own project-reference outputs before PowerForge performs the no-build publish and packages the result.

The release matrix contains self-contained `win-x64`, `win-arm64`, `linux-x64`, and `linux-arm64` archives, ReadyToRun-compiled so opening the first document doesn't wait on the JIT. Windows creates MSI installers for x64 and Arm64 with the same stable upgrade code and a Start menu shortcut. The Debian package owns `/opt`, `/usr/bin`, freedesktop desktop metadata, MIME associations, and the application icon. User preferences and privacy-safe diagnostics remain under the user profile and are intentionally retained during ordinary uninstall.

Studio has its own `0.1.x` release line. The Studio project version, Debian package version, and Windows MSI version must agree for a direct-download release. Both release wrappers pass the committed project version to PowerForge, which rejects a mismatched native installer version. PowerForge resolves one monotonic version for both Windows MSIs and portable ZIPs, applies it to the application binaries, and reserves it through `studio-msi/officeimo-studio` Git tags when building a release. If a previous reservation has advanced the MSI version, update and commit the Studio and native package versions before another release attempt; the wrapper fails before building mismatched assets. NuGet library versions remain independent. Planning is read only; an actual Windows build with this release config reserves the version remotely, even when signing is disabled. For unsigned local package tests, use an isolated temporary copy of the config with signing disabled and the version authority changed to `LocalFile` with a task-owned state path. Never publish those test artifacts.

`Build-StudioWindowsRelease.ps1` stages the two signed MSI files, two portable ZIPs, Windows checksums and release manifest, and the three-file WinGet manifest set. For a release candidate, record the checkout's exact commit, then run the wrapper once with `-Publish` from a clean checkout: PowerForge binds the binaries and draft `Studio-v<version>` GitHub tag to that commit and uploads those exact bytes in the same build. Running the wrapper a second time builds new bytes and reserves a new version; it is not a way to publish the qualified candidate.

`Build-StudioLinuxRelease.ps1` stages the x64 and Arm64 Debian packages and portable ZIPs without publishing them. Run it from a clean Linux checkout at the **same exact commit** as the Windows draft. Compare its staged hashes and package metadata to `linux-release-manifest.json` and `linux-SHA256SUMS.txt`. Once both architectures pass installation and launch checks, verify that the GitHub draft tag points to that commit, then upload the four staged Linux packages plus those two Linux metadata files to that draft. The Windows and Linux manifests each cover their own platform; both must be present and verified. Download all eight draft packages and compare their hashes to the staged files before promoting the release. The website shows each platform only when both installer and portable assets for both architectures exist in the published release.

```powershell
$version = '<qualified Studio version>'
$sourceCommit = (git rev-parse HEAD).Trim()
$draft = gh release view "Studio-v$version" -R EvotecIT/OfficeIMO --json isDraft,targetCommitish | ConvertFrom-Json
if (-not $draft.isDraft -or $draft.targetCommitish -ne $sourceCommit) { throw 'The Windows draft does not match this Linux source commit.' }
$linuxRoot = 'Artifacts/Studio/LinuxRelease'
$linuxAssets = @(
    "$linuxRoot/GitHub/officeimo-studio_${version}_amd64.deb"
    "$linuxRoot/GitHub/officeimo-studio_${version}_arm64.deb"
    "$linuxRoot/GitHub/OfficeIMO-Studio-linux-x64-PortableCompat.zip"
    "$linuxRoot/GitHub/OfficeIMO-Studio-linux-arm64-PortableCompat.zip"
    "$linuxRoot/linux-release-manifest.json"
    "$linuxRoot/linux-SHA256SUMS.txt"
)
foreach ($asset in $linuxAssets) { if (-not (Test-Path -LiteralPath $asset)) { throw "Missing Linux release asset: $asset" } }
# Verify package metadata, architecture, executable permissions, hashes, and launch before uploading.
gh release upload "Studio-v$version" @linuxAssets -R EvotecIT/OfficeIMO
```

The Windows release wrapper requires public PSPublishModule 3.0.146 or later. The Linux release wrapper requires PSPublishModule 3.0.152 or later for native installer release-asset staging. An older build may produce a Debian package without including it in the staged release assets.

Before promoting, compare downloaded asset hashes to the staged checksums, verify Authenticode and timestamp evidence, and exercise Windows install, upgrade, launch, and uninstall on x64 and Arm64. Exercise Linux install, launch, and uninstall on x64 and Arm64. Confirm the draft contains all eight matching Windows and Linux packages, both platform manifests and checksum files, and that its `targetCommitish` equals the source commit recorded at build time. Only after that acceptance, publish the same release with `gh release edit "Studio-v$version" -R EvotecIT/OfficeIMO --target $sourceCommit --draft=false`. This step changes the release visibility without rebuilding artifacts. Verify the resulting tag ref. WinGet submission and Store distribution are separate channels.

```powershell
$version = '<qualified Studio version>'
$sourceCommit = '<exact commit recorded before the release build>'
$draft = gh release view "Studio-v$version" -R EvotecIT/OfficeIMO --json isDraft,targetCommitish,assets | ConvertFrom-Json
if (-not $draft.isDraft -or $draft.targetCommitish -ne $sourceCommit) { throw 'Studio draft does not match the qualified source commit.' }
# Complete the downloaded-asset qualification described above before the next command.
gh release edit "Studio-v$version" -R EvotecIT/OfficeIMO --target $sourceCommit --draft=false
$tagCommit = gh api "repos/EvotecIT/OfficeIMO/git/ref/tags/Studio-v$version" --jq '.object.sha'
if ($tagCommit -ne $sourceCommit) { throw 'Published Studio tag does not match the qualified source commit.' }
gh release view "Studio-v$version" -R EvotecIT/OfficeIMO --json isDraft,assets
```

The website reads published Studio assets from the release hub. It shows Windows MSI and portable links, or Linux Debian and portable links only when the complete asset set for that platform and both architectures is present in a published release. Otherwise it points to the source build guide. Before a public release, verify exact asset hashes and applicable signatures, then test clean installation, upgrade, uninstall, and launch on supported systems. WinGet catalog acceptance is a separate public-state check.

Windows binaries and the MSI use the existing OfficeIMO Authenticode certificate profile and a trusted timestamp. A missing signing tool, certificate, or timestamp is a release failure. Do not disable signing for a public artifact.

MSI updates install a newer signed artifact over the existing identity. The MSI installs for all users under `Program Files`; installation, upgrades and removal require administrator approval. Studio runs as a normal user. Microsoft Store distribution through an MSI keeps the installer-based update model. Building artifacts does not publish them.

## Distribution channels

| Platform | Available from this build | Open work |
| --- | --- | --- |
| Windows | MSI and portable ZIP | Microsoft Store, WinGet and Scoop entries |
| Linux | Debian package and portable ZIP | Flatpak and RPM |
| Mac, iPad and iPhone | Built from source | App Store, TestFlight and a notarized Mac download |

The [Studio roadmap](../../Docs/Roadmap/studio.md#installing-and-updating) lists the open work. An Android app isn't planned; the browser tools cover phones. AppImage and Snap wait for demand. A built package proves only what was checked in it, not printing, scanning, store approval, updates or untested processors.

## WinGet and Microsoft Store catalogs

For WinGet alone, dispatch **Update Studio catalogs** with the Studio tag, channel `winget` and an empty delivery ID. Leave execution disabled for preflight. The workflow checks for an existing version or open PR before reserving a submission. Store or combined runs need a delivery ID. A later Store run can extend a WinGet receipt for the same verified release. A WinGet retry that omits the ID reuses the combined receipt’s original delivery ID and revalidates the Store assets.

Reuse the signed MSI assets from a published Studio release. Download its two
Windows MSIs, `windows-release-manifest.json` and `windows-SHA256SUMS.txt` into one
directory, then publish those exact MSI bytes as a public immutable delivery
release. Prepare and submit both catalogs with PowerForge on Windows:

```powershell
./Build/Studio/Invoke-StudioCatalog.ps1 -Action Prepare -AssetRoot ./downloads `
    -OutputPath ./Artifacts/Studio/Catalog -DeliveryReleaseId '<public delivery release ID>'
./Build/Studio/Invoke-StudioCatalog.ps1 -Action Submit -OutputPath ./Artifacts/Studio/Catalog
./Build/Studio/Invoke-StudioCatalog.ps1 -Action Submit -OutputPath ./Artifacts/Studio/Catalog -Execute
./Build/Studio/Invoke-StudioCatalog.ps1 -Action Status -OutputPath ./Artifacts/Studio/Catalog
```

Choose a new output directory for each preparation. The shared engine verifies
release checksums, MSI Authenticode trust and installer identity, version and
architecture, then generates the WinGet manifests and Store package JSON.
The product profile maps the delivery release ID to immutable branded Store
URLs and verifies their downloaded bytes. Submission preflight runs WinGet
validation and checks both channels' remote hashes. `Submit` performs preflight;
`-Execute` sends the selected update. Use `-Channel winget` or `-Channel store`
to run one channel. `catalog-update.json` records completed submissions so
repeating the same command skips them; `Status` reads remote state without
updating packages. An uncertain attempt requires explicit reconciliation with
the remote service before retrying. Keep the prepared directory and receipt.
Verify embedded executable signatures and exercise installation, upgrade,
launch and removal on the claimed architectures before catalog acceptance.
WinGet submission creates a pull request in Microsoft's package repository;
catalog availability requires its validation and acceptance.

The Store reuses the same signed MSI bytes and `/qn /norestart` switches. Its
package URLs must return those bytes directly over HTTPS without redirection.
GitHub release download URLs redirect and are rejected by Partner Center.
`powerforge.catalog.json` supplies the immutable URL template and artifact keys;
no manual package URL editing is required. WinGet retains its GitHub release URLs.
Create a company developer account once, then reserve **OfficeIMO Studio** as an
MSI/EXE product. Complete the first submission in Partner Center: package URLs,
availability, properties, age ratings, description, screenshots, support and
[privacy policy](https://officeimo.com/studio/privacy/). Listing claims and
screenshots must describe the submitted release, rather than newer source.
See [Microsoft's MSI requirements](https://learn.microsoft.com/en-us/windows/apps/publish/publish-your-app/msi/app-package-requirements)
and [first-submission API boundary](https://learn.microsoft.com/en-us/windows/apps/publish/store-submission-api).

For later package updates, associate an Entra application with the required
Partner Center role once. Supply `PARTNER_CENTER_TENANT_ID`,
`PARTNER_CENTER_CLIENT_ID`, `PARTNER_CENTER_CLIENT_SECRET` and
`WINGET_CREATE_GITHUB_TOKEN` through local environment variables or the
`studio-catalog` GitHub environment. The checked-in Store config contains only
Studio's product identity and environment variable names.

The **Update Studio catalogs** Actions workflow accepts a published Studio tag,
the public delivery release ID and a channel. Its default is preflight; select
the execute input to submit. It requalifies the signed release assets, restores
matching progress from a verified dispatch of the same workflow and branch,
and archives intent before publishing. Select `verify-authentication` while
leaving `execute` false to check publishing credentials and Store API readiness.
The shared workflow prepares and verifies its catalog tools in task scratch.
Without confirmed receipt history,
check both catalogs and select `confirm-no-prior-submission` before executing.
This includes the first submission of a new version; a preflight alone never
confirms missing history. A canceled or uncertain run
stops instead of automatically repeating a remote mutation. Retain its receipt
artifacts; reconcile them using the [shared catalog update commands](https://github.com/EvotecIT/PSPublishModule/blob/main/Docs/PSPublishModule.CatalogUpdates.md).
Store certification and WinGet moderator acceptance remain separate from
submission. This package-only update preserves the listing and age ratings;
update them separately when product behavior or listing claims change.

PowerForge owns the commands and reusable workflow. Other MSI products supply
their own catalog profile, release metadata, Store identity and public artifact
keys, then call the same workflow.

The Mac, iPad and iPhone editions are the native apps in [`Apple/OfficeIMOStudio`](../../Apple/OfficeIMOStudio/README.md); [Apple/README.md](Apple/README.md) covers their engine and App Store tooling.

Linux AppImage/Flatpak/RPM and any future native format belong in reusable PowerForge packaging rather than Studio-local scripts. The portable archives, MSI and Debian package are build outputs only; the build does not publish them.
