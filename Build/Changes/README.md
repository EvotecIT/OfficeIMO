# Changes and upgrade notes

Two folders hold everything users read about a release:

- `Build/Changes`: what changed, one file per change. It feeds the GitHub release notes and the [What changed](https://officeimo.com/changelog/) view on officeimo.com.
- `Build/ApiMap/<version>`: how to update code for a breaking change, one entry per API change. It feeds `Docs/Migration`, the [Upgrade](https://officeimo.com/upgrading/) view and the breaking-changes section of each release. [`Build/ApiMap/README.md`](../ApiMap/README.md) describes its files.

Both views on the website are built from these folders by `Website/scripts/Build-Releases.ps1`. Edit the files here, never the generated pages.

## The rule

Every pull request with a change users notice adds one change file. If the change breaks code written for the previous release, it also adds an entry to the API map and lists that entry under `breaking` in the change file.

The validator checks both directions: a change file can't name an API map entry that doesn't exist, and every API map entry from 4.0 on must be listed by a change. So a breaking change can't ship without its upgrade note, and an upgrade note can't exist without its change.

## Adding a change

Add a file to `unreleased/`, named after the change in lowercase words joined by hyphens, for example `unreleased/csv-quoted-tabs.json`:

```json
{
  "kind": "fixed",
  "packages": ["OfficeIMO.Csv"],
  "description": "CSV reads keep tabs inside quoted fields.",
  "pr": 4400
}
```

A breaking change names its API map entries as `<area>/<entry id>`:

```json
{
  "kind": "changed",
  "packages": ["OfficeIMO.Pdf"],
  "description": "The PDF content builder drops the `Add` prefix.",
  "breaking": ["pdf/pdf-content-builder-names"]
}
```

| Field | Meaning |
| --- | --- |
| `kind` | `added`, `changed`, `fixed`, `removed` or `performance`. |
| `packages` | The package IDs it affects, `PSWriteOffice`, `OfficeIMO Studio` or `Website`, or `*` for every package. |
| `description` | One or two sentences of Markdown, saying what changed for the user. |
| `pr` | The pull request number, once the pull request is open. |
| `breaking` | For a breaking change: the API map entries that describe it, from `Build/ApiMap/<major.minor>/<area>.json`. One change can list several entries. |

Unreleased changes are checked against the API map folder of the next version, read from `<VersionPrefix>` in `Sources/OfficeIMO.Word/OfficeIMO.Word.csproj`. When `Build/ApiMap` already has a folder for a later version, that version is used, so upgrade notes can be written before the version numbers change.

## What CI checks

Every library package records its public API in `Sources/<project>/PublicAPI.Shipped.txt` (the last release) and `PublicAPI.Unshipped.txt` (what changed since), with framework-only declarations under `PublicAPI/<framework>/`. [`Build/ApiMap/README.md`](../ApiMap/README.md#shipped-public-api-baselines) describes the files. The release-notes workflow compares them with the base branch, so it knows when a pull request changed the API:

- **The API changed:** the pull request must add or edit a file in `unreleased/`.
- **Shipped API was removed or changed** (a line removed from `PublicAPI.Shipped.txt`, or a `*REMOVED*` line added to `PublicAPI.Unshipped.txt`): one of the pull request's change files must list the upgrade notes under `breaking`.
- **Every `breaking` reference names an API map entry, and every API map entry is referenced.**

Moving lines from Unshipped to Shipped at a release, or reordering them, doesn't count as a change. For an API change users never see, such as test-only surface or an analyzer baseline reset, add the `no-changelog` label to the pull request; it lifts the first rule only. A breaking change always needs its upgrade notes.

To run the check locally against `master`:

```powershell
./Build/Changes/Test-PullRequestChanges.ps1 -Base origin/master
```

Check your files before pushing:

```powershell
./Build/Changes/Update-Changelog.ps1                          # validates the change files against the API map
./Build/ApiMap/New-MigrationGuide.ps1 -Version 4.1 -Check     # checks the generated upgrade guide
```

The release-notes workflow runs both on pull requests that touch either folder.

## Releasing

`./Build/Build-Release.ps1 -RunMode Publish -SignModule:$true` validates these files before it builds, against the API map of the `ExpectedVersion` in `Build/project.build.json`. Once the release is published, it folds the unreleased files into `<version>.json` for the version the publisher resolved and replaces the GitHub release notes with the result. The notes open with a breaking-changes section, linking each breaking change to its upgrade notes, followed by the other changes by kind. Commit the changed `Build/Changes` files with the release; pushing them to `master` redeploys the website.

To fold a release by hand:

```powershell
./Build/Changes/Update-Changelog.ps1 -Release -Version 4.0.0 -NotesPath ./Artefacts/ReleaseNotes/OfficeIMO-v4.0.0.md
```

## On the website

- `/changelog/` lists every release with its date and kind counts. A release with breaking changes shows a breaking-changes block that links to the upgrade view, starting at the previous release. Each release has its own anchor, for example `/changelog/#4.0.0`.
- `/upgrading/?from=3.6` lists every breaking change since 3.6, oldest release first, with before and after code where the entry has an example. Each entry links back to its release.

## Earlier releases

The release files up to 3.6.2 were filled from the GitHub Releases of the `OfficeIMO-v*` tags. Each file is named after the `OfficeIMO.Word` version in that release's assets, since early tags carried a date and time instead of a version. Two tags published 1.0.48, and they share one file. Kinds and packages were inferred from the pull request titles.
