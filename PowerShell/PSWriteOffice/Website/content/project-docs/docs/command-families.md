---
title: "PSWriteOffice Command Families"
description: "The generated map of all exported cmdlets and the conceptual guide for each family. Includes PowerShell examples, validation notes, and cmdlet links."
layout: docs
---

The PSWriteOffice website catalog groups every exported cmdlet into exactly one workflow family. The build reads `PSWriteOffice.psd1`; it fails when a featured command is not exported, a new command has no family, or a command uses a verb that has no group.

## Current surface

| Family | Exported commands | Guide |
| --- | ---: | --- |
| Excel | 105 | [Excel automation](/docs/pswriteoffice/excel/) |
| Word | 78 | [Word automation](/docs/pswriteoffice/word/) |
| PDF | 77 | [PDF automation](/docs/pswriteoffice/pdf/) |
| PowerPoint | 54 | [PowerPoint automation](/docs/pswriteoffice/powerpoint/) |
| Markdown | 31 | [Open and text formats](/docs/pswriteoffice/open-text-formats/) |
| Visio | 17 | [Visio diagrams](/docs/pswriteoffice/visio/) |
| Project | 24 | [Project, Access, and EPUB](/docs/pswriteoffice/project-access-epub/) |
| Cross-format operations | 16 | [Automation patterns](/docs/pswriteoffice/automation-patterns/) |
| Notebooks | 14 | [Notebook workflow](/docs/pswriteoffice/automation-patterns/#run-powershell-notebook-cells) |
| YAML | 13 | [Configuration files and data conversion](/docs/pswriteoffice/config-data-formats/) |
| TOML | 13 | [Configuration files and data conversion](/docs/pswriteoffice/config-data-formats/) |
| OpenDocument | 14 | [Open and text formats](/docs/pswriteoffice/open-text-formats/) |
| Access | 11 | [Project, Access, and EPUB](/docs/pswriteoffice/project-access-epub/) |
| RTF | 9 | [Open and text formats](/docs/pswriteoffice/open-text-formats/) |
| Email | 15 | [Open and text formats](/docs/pswriteoffice/open-text-formats/) |
| EPUB | 9 | [Project, Access, and EPUB](/docs/pswriteoffice/project-access-epub/) |
| Reader, extraction, and OCR | 7 | [Reader, extraction, and OCR](/docs/pswriteoffice/reader/) |
| Confluence Cloud | 8 | [Confluence Cloud publishing](/docs/pswriteoffice/confluence/) |
| Before sharing | 8 | [Clean files before sharing](/docs/pswriteoffice/before-sharing/) |
| HTML | 5 | [Open and text formats](/docs/pswriteoffice/open-text-formats/) |
| AsciiDoc and LaTeX | 11 | [Open and text formats](/docs/pswriteoffice/open-text-formats/) |
| Printing | 6 | [PDF operations](/docs/pdf/operations/) |
| OneNote and iWork | 6 | [OneNote](/docs/onenote/) and [iWork](/docs/iwork/) |
| Google Docs and Sheets | 5 | [Export to Google Workspace](/docs/google-workspace/) |
| CSV | 4 | [Configuration files and data conversion](/docs/pswriteoffice/config-data-formats/) |
| Browser data | 10 | [Move browser bookmarks and history](/docs/pswriteoffice/browser-data/) |
| Archives | 12 | [Inspect and extract archives](/docs/pswriteoffice/automation-patterns/#inspect-and-extract-archives) |

Inside each family, the command verb indicates what the command does. For example, `Get-OfficeArchive` appears under Read and inspect, `Expand-OfficeArchive` appears under Extract files, and `New-*Options` commands appear under Settings. The [PowerShell page](/powershell/) lists every command with its aliases and help synopsis.

The total is generated from the module manifest. Aliases are intentionally counted separately because they provide a shorter DSL without replacing the canonical command names in help and automation.

## Reference versus guide

Use this conceptual catalog to choose a family. Use the generated [command reference](/api/powershell/) for exact parameter sets, common parameters, examples, source links, and related commands. Searching the reference for a noun such as `OfficePdf`, `OfficeExcelChart`, or `OfficeDocument` is often faster than scanning a flat alphabetical list.

## Evidence contract

Pester tests generate the catalog from the current module and verify that:

- command and alias totals match the module manifest;
- family counts add up to the full exported command count;
- every featured command is currently exported;
- the family counts in these guides match.

The published catalog lives at `PowerShell/PSWriteOffice/WebsiteArtifacts/documentation/command-catalog.json` in the OfficeIMO repository. It is refreshed for each release, and its tests verify that the docs, examples and API surfaces are enabled at that release's module version.
