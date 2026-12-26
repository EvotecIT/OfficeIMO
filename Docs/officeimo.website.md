# OfficeIMO Website

The OfficeIMO public website lives under [`Website/`](../Website/) and is built with PowerForge.Web from the sibling [`PSPublishModule`](https://github.com/EvotecIT/PSPublishModule) repository.

## Local build

From the website folder:

```powershell
.\build.ps1
```

Recommended local setup when working on the full site pipeline:

```powershell
.\build.ps1 -CI -PowerForgeRoot C:\Support\GitHub\PSPublishModule -PSWriteOfficeRoot C:\Support\GitHub\PSWriteOffice
```

- `-PowerForgeRoot` points to the local PowerForge.Web engine checkout.
- `-PSWriteOfficeRoot` refreshes the PowerShell API snapshot from the sibling `PSWriteOffice` repo before building.

## API inputs

The website publishes two API surfaces.

### .NET package API

Generated from compiled XML docs and assemblies during the website pipeline.

The generated API surface includes the main document packages and their optional integrations. OCR is published as five separate API routes so consumers can see the neutral contract, providers, and format adapters independently:

- `OfficeIMO.Word`
- `OfficeIMO.Excel`
- `OfficeIMO.Markdown`
- `OfficeIMO.PowerPoint`
- `OfficeIMO.Csv`
- `OfficeIMO.Visio`
- `OfficeIMO.Reader`
- `OfficeIMO.Ocr`
- `OfficeIMO.Ocr.Process`
- `OfficeIMO.Ocr.Tesseract`
- `OfficeIMO.Reader.Ocr`
- `OfficeIMO.Pdf.Ocr`

[`Website/pipeline.json`](../Website/pipeline.json) is the complete source of truth for every generated API route.

The merged cross-reference map is committed at [`Website/data/xrefmap.json`](../Website/data/xrefmap.json).

### PSWriteOffice PowerShell API

The PowerShell reference uses the PSWriteOffice release pinned in `Website/site.json`, with checked-in fallback inputs under:

- [`Website/data/apidocs/powershell/PSWriteOffice-Help.xml`](../Website/data/apidocs/powershell/PSWriteOffice-Help.xml)
- [`Website/data/apidocs/powershell/bundle-manifest.json`](../Website/data/apidocs/powershell/bundle-manifest.json)
- [`Website/data/pswriteoffice_command_catalog.json`](../Website/data/pswriteoffice_command_catalog.json)
- [`Website/data/apidocs/powershell/documentation-manifest.json`](../Website/data/apidocs/powershell/documentation-manifest.json)
- [`Website/data/apidocs/powershell/examples/`](../Website/data/apidocs/powershell/examples/)

Those inputs are refreshed by [`Website/scripts/Sync-PSWriteOfficeApiDocs.ps1`](../Website/scripts/Sync-PSWriteOfficeApiDocs.ps1).

The sync script:

- requires an available source checkout to be clean and at the configured release commit
- validates the API bundle's manifest, help, metadata, command names, commit, and component fingerprints before importing it
- generates the documentation catalog through that release's `Build/Export-WebsiteDocumentationCatalog.ps1` and imports its documentation pages together, after checking that the producer and tracked pages are present
- records separate source and derived fingerprints for the catalog and each documentation page, plus the PowerShell navigation; a caller-supplied API export cannot replace the documentation catalog
- mirrors the pinned source's `Examples/` folder into the website fallback folder
- validates checked-in API, catalog, page inventory, and navigation evidence before using fallback content when source inputs are unavailable or incomplete

`-ExportedArtifactsRoot` selects an API bundle and requires an explicit `-PSWriteOfficeRoot`. Documentation still comes from that verified source checkout. `Test-DocumentationContracts.ps1` includes catalog integrity checks, including stale catalogs with unchanged command totals and equivalent Windows/Linux text checkouts.

Between releases the committed PowerShell reference is older than the module in the checkout, and only the website build refreshes it. `Test-DocumentationContracts.ps1`, `Sync-ReferenceNavigation.ps1` and `Build-CapabilityOverview.ps1` then print a warning that lists the added and removed commands, and read commands and help from the module sources. The home page example is then checked for command and parameter names only; its mandatory parameters are checked once the reference is current. `Sync-ReferenceNavigation.ps1` checks `reference_navigation.json` in that state and leaves the generated pages unchanged; run the sync script first to rebuild them locally. Run it before `Build-ShowcaseEvidence.ps1` as well: that script takes the module version from the committed reference, so with an older one it marks the current showcase evidence as invalid.

## CI / GitHub Pages

Website automation lives in:

- [`.github/workflows/website-ci.yml`](../.github/workflows/website-ci.yml)
- [`.github/workflows/deploy-website.yml`](../.github/workflows/deploy-website.yml)

Both workflows:

- check out `PSPublishModule`
- run `sources-sync`, which pulls `EvotecIT/PSWriteOffice` into `Website/projects/pswriteoffice`
- run the PowerShell API sync script
- build the website in CI mode
- verify required output routes before upload/deploy

If the synced repo does not contain the generated help snapshot, the build falls back to the checked-in PowerShell API inputs instead of failing.

## Studio installer downloads

The downloads page links signed Windows Studio MSIs to `downloads.officeimo.com`,
a download host run by Evotec. Microsoft Store submissions of MSI installers need a
stable, publisher-hosted download URL, so the installers are served from there over
HTTPS. The same installers are also published on GitHub Releases, and the downloads
page links both, so people can choose either source.

[`Website/data/studio_installer_downloads.json`](../Website/data/studio_installer_downloads.json)
maps verified GitHub release asset URLs to their branded download URLs and records
the exact sizes and SHA-256 values. The downloads page uses the branded link only
when the release asset matches an entry. Portable archives, Linux packages and
other assets keep their GitHub release links. Installer files are held by the
download host and are not included in the website build.

When adding a release, publish and verify its signed artifacts through Control,
promote the exact release to public stable, and add its verified URL mapping.
Keep objects referenced by Microsoft Store or other catalogs available at their
original versioned URLs. Never replace bytes at a published release path.

Before using a URL in a Store submission, retrieve it without following redirects
and confirm HTTP 200, exact length, SHA-256 and Authenticode signature against the
release. GitHub release URLs remain suitable for WinGet manifests.

## Editing guidance

- Edit authored content in `Website/content/`, `Website/data/`, `Website/site.json`, `Website/pipeline.json`, and theme files under `Website/themes/officeimo/`.
- Do not hand-edit `Website/_site/`, `Website/_temp/`, or copied PSWriteOffice example files.
- `Website/data/release-hub.json` and `Website/data/xrefmap.json` are generated artifacts. Keep intentional structural updates, but avoid committing timestamp-only churn.
- The website build writes the package, capability, conversion route, command-line and statistics data (`documentation_catalog.json`, `office_capabilities.json`, `capability_overview.json`, `office_conversion_routes.json`, `cli/commands.json` and `stats.json` under `Website/data/`) and the capability catalog page. Git ignores these files. To create them locally, run `Build-DocumentationCatalog.ps1`, `Build-CapabilityCatalog.ps1`, `Update-CliCatalog.ps1` and `Build-CapabilityOverview.ps1` from `Website/scripts/` in that order.
