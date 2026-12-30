# Studio distribution

A library release also releases Studio for Windows and Linux from the same commit. PowerForge owns building, signing, packaging and the WinGet and Store submissions; the files here hold Studio's identity and choices.

## What happens in a release

1. `./Build/Build-Release.ps1 -RunMode Publish -SignModule:$true` publishes the libraries, then runs [`Publish-StudioRelease.ps1`](Publish-StudioRelease.ps1) on the same Windows computer. That script builds and signs the Windows packages in a clean checkout of the release commit and drafts the `Studio-v<version>` release.
2. The **Release Studio** workflow builds the Debian packages and archives from that commit. It checks hashes, signatures and timestamps, then installs, starts, upgrades and removes Studio on Windows and Linux, x64 and Arm64. Only then does it publish the draft.
3. The script uploads the two MSI installers to Control and makes them public at a permanent address on `downloads.officeimo.com`, which the Microsoft Store requires.
4. The workflow runs again, finds that address, updates the website and starts **Update Studio catalogs** for WinGet and the Microsoft Store.
5. The script requests a TestFlight build of the [Apple apps](Apple/README.md). Submitting to App Review stays a manual step.

After a failure, run the script again. It skips finished parts and doesn't build a drafted release twice:

```powershell
./Build/Studio/Publish-StudioRelease.ps1 -Source OfficeIMO-v4.1.0 -Plan   # shows the commit, version and state
./Build/Studio/Publish-StudioRelease.ps1 -Source OfficeIMO-v4.1.0
```

If the upload of the Windows packages itself was interrupted, delete the incomplete draft first. The next build takes a new version.

`-Source origin/master` releases a Studio fix between library releases.

**Check Studio channels** runs every day. It starts website and store updates that an earlier run had to leave, and keeps the issue "Studio is not up to date everywhere" open while Studio is behind the libraries, a channel is behind Studio, or a submission failed. The issue closes when nothing is left. WinGet and the Store get four days, because Microsoft reviews some updates by hand.

## Versions

Studio has its own `0.1.x` line. PowerForge takes the version after the last `studio-msi/officeimo-studio/<version>` tag and reserves it with a new tag when a build starts, so a failed build leaves a gap and nobody edits version numbers. `0.1.0` in the project and configuration files marks a development build. The Linux packages take the version of the Windows release.

Planning is read only. Every actual build with `Build-StudioWindowsRelease.ps1` reserves a version on the remote, even with signing off. For an unsigned test package, use a copy of the configuration with signing off and the version authority set to `LocalFile`, and never publish the result.

## One-time setup

- **Release computer:** the signing certificate, Git, .NET, PowerShell 7 with PSPublishModule, the Visual Studio C++ build tools for x64 and Arm64, the Windows SDK, and GitHub CLI signed in with write access to this repository. The Windows draft uses the same token file as the library release. Check that the file referenced by `GitHubAccessTokenFilePath` in `Build/project.build.json` grants write access to this repository.
- **Control:** set `OFFICEIMO_CONTROL_ROOT` to a checkout of the Control tools. With those tools, store a protected profile named `officeimo-studio` for the Windows user that runs releases. Its key needs permission to upload releases of `officeimo-studio`, read them back and make them public. `OFFICEIMO_CONTROL_PROFILE` selects another profile name. Without this setup a release still finishes, the website links GitHub, and the Store step waits.
- **Work folder:** `OFFICEIMO_STUDIO_RELEASE_ROOT` moves the clean checkout to another drive. Keep the path short.
- **Store submissions:** the `studio-catalog` environment holds `PARTNER_CENTER_TENANT_ID`, `PARTNER_CENTER_CLIENT_ID`, `PARTNER_CENTER_CLIENT_SECRET` and `WINGET_CREATE_GITHUB_TOKEN`. The catalog workflow runs on a self-hosted Windows x64 runner.
- **Switch:** nothing is submitted until the repository variable `STUDIO_CATALOG_SUBMIT` is `true`. Before that, the workflow only reports what it would submit.

## WinGet, the Store and Scoop

Every version is submitted to a channel once. After a failed submission the request may still have reached Microsoft, so nothing retries it: check [winget-pkgs](https://github.com/microsoft/winget-pkgs/pulls?q=EvotecIT.OfficeIMO.Studio) or Partner Center first, then start **Update Studio catalogs** by hand. Leave `execute` off to only prepare and verify. `delivery-release-id` is the `rel-officeimo-studio-…` part of the address that `Get-StudioDelivery.ps1 -Version <version>` prints. PowerForge's [catalog guide](https://github.com/EvotecIT/PSPublishModule/blob/main/Docs/PSPublishModule.CatalogUpdates.md) covers receipts and reconciling them.

A Store update replaces the packages only. Change the listing and age ratings in Partner Center when the product changes. Microsoft's [MSI requirements](https://learn.microsoft.com/en-us/windows/apps/publish/publish-your-app/msi/app-package-requirements) need direct HTTPS downloads without redirects, which GitHub doesn't offer.

The release run keeps the WinGet manifests and `officeimo-studio.json` for Scoop as the `studio-catalogs-<tag>` artifact. The Scoop manifest waits for [Scoop Extras #19317](https://github.com/ScoopInstaller/Extras/issues/19317). Its update check reads only `Studio-v<version>` releases, so library releases don't count as Studio updates.

[`Invoke-StudioCatalog.ps1`](Invoke-StudioCatalog.ps1) runs the same preparation and submission locally on Windows.

## Local builds

```powershell
./Build/Studio/Build-Studio.ps1 -Validate
./Build/Studio/Build-Studio.ps1 -Target Studio.Windows -Runtime win-x64
./Build/Studio/Build-Studio.ps1 -Target Studio.Linux -Runtime linux-x64
./Build/Studio/Build-StudioWindowsRelease.ps1 -Plan
./Build/Studio/Build-StudioLinuxRelease.ps1 -ReleaseVersion 0.1.9769 -Plan
```

Always pair a target with its runtime. Don't use `-SkipBuild`: each runtime needs its own project outputs. Debian packages need Linux with `dpkg-deb`.

`Test-StudioInstall.ps1` and `test-studio-install.sh` are the installation checks of the workflow. They change the machine, so use a disposable one.

## What the packages contain

- **Windows:** a signed MSI and a portable ZIP for x64 and Arm64. The MSI installs for all users under `Program Files` with a Start menu shortcut, and a newer MSI replaces the installed version. A missing certificate, signing tool or timestamp stops the build.
- **Linux:** a Debian package and a portable ZIP for x64 and Arm64. The package owns `/opt`, `/usr/bin`, the desktop entry, file types and the icon.
- **Settings:** preferences and diagnostics stay in the user profile through updates and removal.
- **.NET:** the packages are self-contained and compiled ahead of time, so opening the first document doesn't wait. The SDK comes from `global.json`; another SDK version can produce different bytes.
- **Text recognition:** Windows packages include Tesseract, which [`Build-StudioTesseract.ps1`](Tesseract/Build-StudioTesseract.ps1) builds from sources pinned by one vcpkg commit. To update it, change that commit, rebuild, and check recognition on both processors. `tesseract/licenses` and `tesseract/runtime.json` in the package list every linked library. The Debian package depends on `tesseract-ocr`, and the Linux archives use an installed Tesseract.

The [Studio roadmap](../../Docs/Roadmap/studio.md#installing-and-updating) lists the open work, such as Flatpak, RPM and the App Store.
