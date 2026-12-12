---
title: "Open Formats and Text Automation"
description: "Use the smaller PSWriteOffice families for text, interchange, open formats, and managed message workflows. Includes examples and cmdlet links."
layout: docs
aliases:
  - /docs/pswriteoffice/markdown/
---

PSWriteOffice is not limited to the three desktop Office formats. Smaller command families expose the same managed-engine approach for text, open document, and email workflows. Exact command counts for each family are on the [command families](/docs/pswriteoffice/command-families/) page.

## Markdown

The Markdown commands build and inspect typed Markdown. Add headings, paragraphs, lists, task lists, tables, code, callouts, details, front matter, images, quotes, definition lists, and tables of contents. Reader commands expose headings, nodes, tables, and front matter; converters bridge HTML and Word workflows.

Start with the [operations runbook](https://github.com/EvotecIT/OfficeIMO/blob/6d338f9310135c2bac638f910d4974bba438bf16/PowerShell/PSWriteOffice/Examples/Markdown/Recipe-Markdown-OperationsRunbook.ps1) for operational content or the [release notes recipe](https://github.com/EvotecIT/OfficeIMO/blob/6d338f9310135c2bac638f910d4974bba438bf16/PowerShell/PSWriteOffice/Examples/Markdown/Recipe-Markdown-ReleaseNotes.ps1) for publishable change documentation. The [DSL cookbook](/docs/pswriteoffice/dsl-cookbook/) includes both and shows how the same data can also produce Word, Excel, PowerPoint, and PDF output.

The [object composition recipe](https://github.com/EvotecIT/OfficeIMO/blob/6d338f9310135c2bac638f910d4974bba438bf16/PowerShell/PSWriteOffice/Examples/Markdown/Recipe-Markdown-ObjectComposition.ps1) shows explicit document targets, while the [definition guide](https://github.com/EvotecIT/OfficeIMO/blob/6d338f9310135c2bac638f910d4974bba438bf16/PowerShell/PSWriteOffice/Examples/Markdown/Recipe-Markdown-DefinitionGuide.ps1) demonstrates definition lists and reusable reference content.

Use the focused Markdown guides for complete workflows:

- [Read and parse Markdown](/docs/pswriteoffice/markdown-read-parse/)
- [Convert and publish Markdown](/docs/pswriteoffice/markdown-convert-publish/)
- [Convert between Markdown and Word](/docs/pswriteoffice/markdown-word-roundtrip/)

## RTF

The RTF commands create, load, update, convert, and inspect Rich Text Format documents and configure their PDF export. Use RTF when a lightweight rich-text interchange file is the required source or destination, and keep loss-aware conversion diagnostics for complex content.

See [update and convert RTF](https://github.com/EvotecIT/OfficeIMO/blob/6d338f9310135c2bac638f910d4974bba438bf16/PowerShell/PSWriteOffice/Examples/Rtf/Recipe-Rtf-UpdateAndConvert.ps1) for an end-to-end example.

## CSV, YAML, TOML, and data conversion

Configuration and data files have their own guide: [Configuration files and data conversion](/docs/pswriteoffice/config-data-formats/). It covers editing YAML without losing comments, merging overlays, TOML lock files and settings, CSV with explicit quoting rules, and `Convert-OfficeDocument` between JSON, JSON Lines, YAML, TOML, XML, CSV, TSV, and Excel with a report of anything the target cannot hold.

## OpenDocument

OpenDocument commands create, read, convert, and save ODT, ODS, and ODP artifacts through OfficeIMO.OpenDocument. These are native managed workflows rather than LibreOffice automation. Creation is composable from PowerShell: ODT supports headings and paragraphs, ODS supports sheets and typed cells, and ODP supports slides and positioned text boxes.

```powershell
New-OfficeOpenDocument -Kind Text -Path .\Report.odt -Content {
    Add-OfficeOpenDocumentHeading -Text 'Service report' -Level 1
    Add-OfficeOpenDocumentParagraph -Text 'Generated without desktop Office or LibreOffice.'
}

New-OfficeOpenDocument -Kind Spreadsheet -Path .\Status.ods -Content {
    Add-OfficeOpenDocumentSheet -Name Services -Content {
        Set-OfficeOpenDocumentCell -Row 0 -Column 0 -Value 'Service'
        Set-OfficeOpenDocumentCell -Row 0 -Column 1 -Value 'Healthy'
        Set-OfficeOpenDocumentCell -Row 1 -Column 0 -Value 'Directory'
        Set-OfficeOpenDocumentCell -Row 1 -Column 1 -Value $true
    }
}
```

Use `New-OfficeWordOpenDocumentOptions`, `New-OfficeExcelOpenDocumentOptions`, or `New-OfficePowerPointOpenDocumentOptions` when conversion needs explicit fidelity or resource controls. The raw OfficeIMO option parameters remain available as an advanced escape hatch.

## Email

The Email commands load and save messages and mailbox files through OfficeIMO.Email, and their option builders expose the safety and fidelity policies. The underlying engine covers multiple message, personal-information, store, and address-book families; exact support and diagnostics belong to the generated command/API reference.

For an offline Outlook PST, plan the migration to Thunderbird Local Folders, publish the verified
bundle, and reopen it to check folder, message, and attachment evidence.

```powershell
Get-OfficeEmailMigrationPlan -LiteralPath ./Outlook.pst -OutputDirectory ./ImportedMail -LossPolicy Report
Convert-OfficeEmailStore -LiteralPath ./Outlook.pst -OutputDirectory ./ImportedMail -LossPolicy Report
Test-OfficeEmailMigration -LiteralPath ./ImportedMail
```

The default loss policy blocks publication when conversion would lose information. Choose
`-LossPolicy Report` to accept the reported losses. To continue from a checkpoint, repeat
`Convert-OfficeEmailStore` with the same source, destination, loss policy and `-MaxItems` value,
and add `-Resume`.

[Mailozaurr](https://github.com/EvotecIT/Mailozaurr) handles transport, authentication, connected
mailbox operations, and delivery. The
[PDF delivery recipe](https://github.com/EvotecIT/OfficeIMO/blob/6d338f9310135c2bac638f910d4974bba438bf16/PowerShell/PSWriteOffice/Examples/Integrations/Recipe-Mailozaurr-PdfDelivery.ps1)
shows the handoff. PSWriteOffice creates the attachment and Mailozaurr saves a local EML review
package. Delivery requires `-Send` and SMTP settings.

Advanced safety and fidelity controls are also PowerShell-native. Use `New-OfficeEmailReaderOptions`, `New-OfficeEmailWriterOptions`, `New-OfficeEmailStoreReaderOptions`, `New-OfficeEmailMailboxReaderOptions`, and `New-OfficeEmailMailboxWriterOptions`; their output binds directly to the matching `-Options` or `-StoreOptions` parameter. You do not need a hashtable, `New-Object`, or an OfficeIMO constructor.

## AsciiDoc and LaTeX

Each family provides a small set of bounded interoperability commands for reading, saving, and bridging through Markdown. These are explicit profiles, not a claim to implement every extension or package in the wider AsciiDoc or TeX ecosystems.

## HTML review

`Convert-OfficeDocument -To Html` creates HTML review output. `Export-OfficeDocumentImage -Text $html -From Html -OutputDirectory ./pages` renders HTML pages to images; `ConvertTo-OfficeDocumentImage` returns native image results in memory. Use the [HTML review examples](https://github.com/EvotecIT/OfficeIMO/tree/6d338f9310135c2bac638f910d4974bba438bf16/PowerShell/PSWriteOffice/Examples) to build a browser-review step without discarding the source document.
