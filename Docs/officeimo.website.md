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

The [PDF samples](https://officeimo.com/showcase/pdf/) are the programs in `Build/DocumentationExamples/PdfGallery`. After changing one, run `./Website/scripts/Build-PdfSamples.ps1 -ExampleId <id>`: it runs the program and updates the PDF, the page pictures and the code on the website. `Sync-ShowcaseWalkthroughs.ps1 -Check`, which the site build runs, fails when a program and its published PDF do not match.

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

The website build runs `Website/scripts/Build-StudioDownloads.ps1`, which finds the
permanent addresses of the newest Studio release through the public "latest" address
and writes them to `Website/data/studio_installer_downloads.json`. Git ignores that
file. An address is used only when its SHA-256 matches the installer on GitHub.
Otherwise the page links the GitHub file, as it always does for portable archives and
Linux packages.

A Studio release uploads the installers and starts the website build; see
[Studio distribution](../Build/Studio/README.md). Keep the files referenced by the
Microsoft Store available at their permanent addresses, and never replace the bytes
at such an address.

## Editing guidance

- Edit authored content in `Website/content/`, `Website/data/`, `Website/site.json`, `Website/pipeline.json`, and theme files under `Website/themes/officeimo/`.
- Do not hand-edit `Website/_site/`, `Website/_temp/`, or copied PSWriteOffice example files.
- `Website/data/release-hub.json` and `Website/data/xrefmap.json` are generated artifacts. Keep intentional structural updates, but avoid committing timestamp-only churn.
- The website build writes the package, capability, conversion route, command-line and statistics data (`documentation_catalog.json`, `office_capabilities.json`, `capability_overview.json`, `office_conversion_routes.json`, `cli/commands.json` and `stats.json` under `Website/data/`) and the capability catalog page. Git ignores these files. To create them locally, run `Build-DocumentationCatalog.ps1`, `Build-CapabilityCatalog.ps1`, `Update-CliCatalog.ps1` and `Build-CapabilityOverview.ps1` from `Website/scripts/` in that order.
