---
title: "What PSWriteOffice Covers"
description: "A practical map of PSWriteOffice's manifest-derived commands, workflow families, OfficeIMO relationship, and supported automation outcomes."
layout: docs
---

Use PSWriteOffice when a PowerShell job needs to create, convert, inspect, repair, or publish documents without automating desktop Office applications. The module is a thin PowerShell surface over the OfficeIMO libraries, so scripts and .NET applications use the same document engines and file-format behavior.

The module manifest is the source of truth for exported cmdlets and aliases. The generated command catalog derives the current totals and family breakdown from `PSWriteOffice.psd1` so the documentation stays aligned with the packaged module.

## Choose the surface by outcome

| Need | Start with | Why |
| --- | --- | --- |
| Produce a report or template-driven artifact | Word, Excel, PowerPoint, or PDF DSL | Script blocks keep composition close to the data and make repeated jobs readable. |
| Update an existing file | `Open-*`, `Get-*`, `Set-*`, `Update-*`, and `Save-*` commands | The object remains in the OfficeIMO model while the script performs targeted changes. |
| Review or diagnose files | inspection, preflight, comparison, and HTML export commands | Read-only diagnostics can run before a job decides whether to change or reject an artifact. |
| Normalize many formats | Reader commands | One result model exposes documents, chunks, hierarchy, tables, visuals, assets, warnings, and provenance. |
| Convert between formats or place reusable visuals | `Convert-OfficeDocument` and visual commands | Conversion behavior stays in the matching OfficeIMO adapter. PDF input can also be reconstructed as editable Word, Excel, or PowerPoint content. |
| Edit configuration or move data between formats | `Open-OfficeYaml`, `Open-OfficeToml`, `Import-OfficeToml`, and `Convert-OfficeDocument` | YAML and TOML edits keep comments and layout, and data conversions report anything the target format cannot hold. See [Configuration files and data conversion](/docs/pswriteoffice/config-data-formats/). |
| Share a file outside your team | `Get-OfficeDocumentInfo -HiddenData` and `Remove-OfficeHiddenData` | Comments, authors, speaker notes, image metadata and AI labels are listed and removed into a cleaned copy, with an outcome for every item. See [Clean files before sharing](/docs/pswriteoffice/before-sharing/). |
| Check protected-content support before automation | `Get-OfficeDocumentCapability -Protection` | Filterable, typed capability rows show supported operations, limits, and incomplete format coverage before a workflow handles a protected file. |

## Major families

- **Excel — 105 commands:** authoring, reading, charts, pivots, validation, comments, templates, comparison, repair, accessibility, streaming, visual placement, and image export.
- **Word — 78 commands:** sections, paragraphs, lists, tables, fields, content controls, review, mail merge, visual placement, and conversion settings. Merging and protecting whole documents are cross-format operations (`Merge-OfficeDocument`, `Protect-OfficeDocument`).
- **PDF — 77 commands:** composition, structured reading, explicit Word/Excel/PowerPoint/Markdown/RTF export, editable Office reconstruction, text and image extraction, searchable OCR output, merge/split, pages, forms, annotations, attachments, signatures, compliance, redaction, optimization, visual placement, and diagnostics.
- **Printing — 6 commands:** print any document OfficeIMO can turn into PDF on a named queue or IPP printer, read printer capabilities, and follow or cancel jobs. Requires PowerShell 7.6 or newer.
- **PowerPoint — 54 commands:** slides, sections, shapes, charts, tables, notes, themes, layouts, transitions, visual placement, import, inspection, and HTML review.
- **Cross-format operations — 17 commands:** inspect, compare, validate, repair, protect, combine, split, merge the changes of two people, convert, and render documents to images with limits and reports. See [Choose a conversion route](/docs/pswriteoffice/conversion-routes/).
- **Notebooks — 14 commands:** open and edit Jupyter notebooks, run PowerShell cells, inspect saved results, and export documents and charts offline. See the [notebook workflow](/docs/pswriteoffice/automation-patterns/#run-powershell-notebook-cells).
- **Before sharing — 9 commands:** list and remove comments, authors, hidden content, image metadata and AI labels, and inspect Content Credentials or sign files with them. Accessibility checks run through `Test-OfficeDocument -Check Accessibility`. See [Clean files before sharing](/docs/pswriteoffice/before-sharing/).
- **YAML — 13 commands:** edit files without losing comments or layout, merge overlays, validate, and convert to and from objects. See [Configuration files and data conversion](/docs/pswriteoffice/config-data-formats/).
- **TOML — 13 commands:** edit files without losing comments or layout, and read and write settings and lock files as PowerShell objects. See [Configuration files and data conversion](/docs/pswriteoffice/config-data-formats/).
- **CSV — 4 commands:** import and export delimited data with explicit quoting, encoding, and formula-injection rules.
- **Archives — 12 commands:** create, list, read, verify, edit and extract ZIP, TAR, 7z and other archives, and compress or decompress single gzip, Zstandard, xz and other streams. See [Inspect and extract archives](/docs/pswriteoffice/automation-patterns/#inspect-and-extract-archives).
- **Browser data — 10 commands:** move bookmarks between browsers and PCs, export bookmarks and history, list extensions, and back up browser profiles. See [Move browser bookmarks and history](/docs/pswriteoffice/browser-data/).
- **Project — 24 commands:** create and schedule tasks, resources and assignments; exchange mapped tables; save native MPP or Project XML and export reports. See [Project, Access, and EPUB](/docs/pswriteoffice/project-access-epub/).
- **Access — 11 commands:** inspect native MDB/ACCDB schemas and rows, and create inert table databases from PowerShell objects.
- **EPUB — 9 commands:** build publications from chapters, resources and metadata, then inspect and save the package.
- **OneNote and iWork — 6 commands:** read offline OneNote sections and notebooks, and Apple Pages, Numbers and Keynote packages.
- **Google Docs and Sheets — 5 commands:** sign in with a service account and export Word documents to Google Docs and workbooks to Google Sheets.
- **Confluence Cloud — 8 commands:** plan, create, update, and remove pages; preserve managed sections; and list, upload, or download attachments.
- **Markdown, Visio, Reader, OCR, HTML, and open formats:** typed Markdown, VSDX diagrams and stencils, normalized extraction, local image OCR, HTML conversion settings, RTF, ODT/ODS/ODP, email, AsciiDoc, and LaTeX workflows.

## How the documentation fits together

Conceptual guides answer which workflow to choose and how objects move through a script. The generated [command reference](/api/powershell/) owns parameter sets, accepted values, pipeline behavior, and source links. The [example gallery](https://github.com/EvotecIT/OfficeIMO/tree/master/PowerShell/PSWriteOffice/Examples) provides copyable end-to-end scripts.

When a guide and command page appear to disagree, use the current command reference and report the guide mismatch. The catalog validation prevents command totals from drifting, while examples and help remain the executable source for exact syntax.
