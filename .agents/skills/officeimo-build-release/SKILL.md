---
name: officeimo-build-release
description: Use when building, packaging, releasing, or validating OfficeIMO and PSWriteOffice artifacts. Prefer repo-standard build and PowerForge/PSPublishModule entrypoints over consumer-local packaging logic.
---

# OfficeIMO Build Release

Use this skill for OfficeIMO build, package, release, website, and downstream validation work.

## Golden Path

1. Inspect the current branch and dirty state first.
2. Prefer repo-standard entrypoints.
   - Use `Build/Build-Release.ps1` for coordinated OfficeIMO/PSWriteOffice builds and publication; see `Docs/building-and-releasing.md`.
   - Use `Build/Build-Module.ps1 -IncludePackages:$false` only for local unsigned module iteration.
   - Use solution and project builds for local compile evidence.
   - Use `Website/build.ps1` and website pipeline files for OfficeIMO.com changes.
   - Use shared PowerForge or PSPublishModule behavior when packaging logic is involved.
3. Keep generated output narrow.
   - If docs are generated, update the source of truth and regenerate.
   - If a validation command dirties broad generated docs outside the intended change, inspect and keep only intentional files.
4. Distinguish release layers before answering whether a fix is available.
   - Local source
   - Open PR
   - Merged branch
   - Release tag
   - NuGet or PSGallery package
   - Installed downstream version
5. For PDF or conversion release work, include at least one artifact-level proof, not just compile success.
6. Release notes come from `Build/Changes`, upgrade notes from `Build/ApiMap`; `Build/Changes/README.md` is the contract.
   - Each user-visible PR adds `Build/Changes/unreleased/<short-name>.json`; breaking changes also add API map entries and list them under `breaking`, then regenerate `Docs/Migration` with `Build/ApiMap/New-MigrationGuide.ps1 -Version <major.minor>`.
   - Before pushing, run `Build/Changes/Update-Changelog.ps1` and `Build/Changes/Test-PullRequestChanges.ps1 -Base origin/master`.
   - A publish run of `Build/Build-Release.ps1` validates these files, folds `unreleased/` into `<version>.json` and rewrites the GitHub release notes. Commit the folded `Build/Changes` files with the release.
   - Don't write release notes or upgrade notes by hand: not in `MIGRATION.md`, `Docs/Migration` or anywhere else. `MIGRATION.md` only gains a row when a new version starts.

## Useful Checks

```powershell
dotnet build OfficeIMO.slnx -c Release
dotnet test Sources\OfficeIMO.Word.Tests\OfficeIMO.Word.Tests.csproj -c Release
dotnet test Sources\OfficeIMO.Excel.Tests\OfficeIMO.Excel.Tests.csproj -c Release
dotnet test Sources\OfficeIMO.Shared.Tests\OfficeIMO.Shared.Tests.csproj -c Release
pwsh Website\build.ps1 -Mode dev
git diff --check
```

Run the smallest useful subset when the task is narrow, and expand when public contracts, packaging, or generated website output changes.
