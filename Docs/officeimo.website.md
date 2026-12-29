# OfficeIMO Website

The OfficeIMO public website lives under [`Website/`](../Website/) and is built with PowerForge.Web from the sibling [`PSPublishModule`](https://github.com/EvotecIT/PSPublishModule) repository.

## Local build

From the website folder:

```powershell
.\build.ps1
```

Recommended local setup when working on the full site pipeline:

```powershell
.\build.ps1 -CI -PowerForgeRoot C:\Support\GitHub\PSPublishModule
```

- `-PowerForgeRoot` points to the local PowerForge.Web engine checkout.
- `-PSWriteOfficeRoot` builds the PowerShell pages from the module in another OfficeIMO checkout. By default they come from this one.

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

[`Website/scripts/Sync-PSWriteOfficeApiDocs.ps1`](../Website/scripts/Sync-PSWriteOfficeApiDocs.ps1) builds the PowerShell part of the site from `PowerShell/PSWriteOffice` in the same checkout. The website build runs it first, and Git ignores its output:

- `Website/data/apidocs/powershell/`: command help, metadata and examples for `/api/powershell/`. This part builds the module, so it needs PSPublishModule and committed sources.
- `Website/content/docs/pswriteoffice/` and `Website/data/pswriteoffice_command_catalog.json`: the guides and the command catalog, copied and derived from the module sources.

It also updates the PSWriteOffice section of `Website/content/docs/toc.json`. Manifests beside the output record the source commit and a fingerprint of each file. A second run keeps the output when the module, the libraries and the build scripts are unchanged.

In a fresh checkout, `Sync-PSWriteOfficeApiDocs.ps1 -GuidesOnly` writes the guides and the catalog in seconds. That is enough for `Build-ApiCrossLinks.ps1`, `Test-DocumentationContracts.ps1` and `Sync-ReferenceNavigation.ps1`, which then print a warning and read commands and help from the module sources. With the full reference, the home page example is also checked for its mandatory parameters, and `Sync-ReferenceNavigation.ps1` rewrites the generated pages instead of only checking `reference_navigation.json`. Run the script in either form before `Build-ShowcaseEvidence.ps1` too: it reads the module version from the copied manifest.

The [PDF samples](https://officeimo.com/showcase/pdf/) are the programs in `Build/DocumentationExamples/PdfGallery`. After changing one, run `./Website/scripts/Build-PdfSamples.ps1 -ExampleId <id>`: it runs the program and updates the PDF, the page pictures and the code on the website. `Sync-ShowcaseWalkthroughs.ps1 -Check`, which the site build runs, fails when a program and its published PDF do not match.

## CI / GitHub Pages

Website automation lives in:

- [`.github/workflows/website-ci.yml`](../.github/workflows/website-ci.yml)
- [`.github/workflows/deploy-website.yml`](../.github/workflows/deploy-website.yml)

Both workflows:

- check out `PSPublishModule`
- build the PowerShell reference from the module in the checkout
- build the website in CI mode
- verify required output routes before upload/deploy

A PR that only adds documentation (`Docs/**` or a package README) doesn't build the full site. It checks the package lists and format tables, builds the website data such as the roadmap, runs the content checks and renders every page without the API reference. After the merge, `website-ci.yml` builds the full site on `master` without deploying it, unless the same merge starts the deployment. `Docs/Compatibility/generated` is website data, so a change there builds the full site in the PR.

Every PR also runs `python Build/validate_documentation_links.py`, which fails when a guide, package README or website page links to a file in this repository that doesn't exist.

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
- `Website/data/xrefmap.json` is a generated artifact. The build refreshes it, and the first cross-link pass reads the committed copy. Keep intentional structural updates, but avoid committing timestamp-only churn.
- The website build writes the package, capability, conversion route, command-line and statistics data and the release list for the downloads page (`documentation_catalog.json`, `office_capabilities.json`, `capability_overview.json`, `office_conversion_routes.json`, `cli/commands.json`, `stats.json` and `release-hub.json` under `Website/data/`) and the capability catalog page. Git ignores these files. To create them locally, run `Build-DocumentationCatalog.ps1`, `Build-CapabilityCatalog.ps1`, `Update-CliCatalog.ps1` and `Build-CapabilityOverview.ps1` from `Website/scripts/` in that order.
