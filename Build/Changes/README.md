# Changes

The changelog behind the GitHub release notes and the [changelog page](https://officeimo.com/changelog/) on officeimo.com. [`changes.schema.json`](changes.schema.json) describes both file shapes.

## Adding a change

A pull request with a change users notice adds one file to `unreleased/`, named after the change in lowercase words joined by hyphens, for example `unreleased/csv-quoted-tabs.json`:

```json
{
  "kind": "fixed",
  "packages": ["OfficeIMO.Csv"],
  "description": "CSV reads keep tabs inside quoted fields.",
  "pr": 4400
}
```

| Field | Meaning |
| --- | --- |
| `kind` | `added`, `changed`, `fixed`, `removed` or `performance`. |
| `packages` | The package IDs it affects, or `PSWriteOffice`, `OfficeIMO Studio` or `Website`. |
| `description` | One or two sentences of Markdown, saying what changed for the user. |
| `pr` | The pull request number. |

Breaking changes also need an entry in the upgrade notes under `Build/ApiMap`.

## Releasing

`./Build/Build-Release.ps1 -RunMode Publish -SignModule:$true` validates these files before it builds. Once the release is published, it folds the unreleased files into `<version>.json` for the version the publisher resolved and replaces the GitHub release notes with the result. Commit the changed `Build/Changes` files with the release; pushing them to `master` redeploys the website. To do it by hand:

```powershell
./Build/Changes/Update-Changelog.ps1 -Release -Version 4.0.0 -NotesPath ./Artefacts/ReleaseNotes/OfficeIMO-v4.0.0.md
```

Run `./Build/Changes/Update-Changelog.ps1` without parameters to validate every file; CI runs it on pull requests that touch this folder.

The release files up to 3.6.2 were filled from the GitHub Releases of the `OfficeIMO-v*` tags. Their kinds and packages were inferred from the pull request titles.
