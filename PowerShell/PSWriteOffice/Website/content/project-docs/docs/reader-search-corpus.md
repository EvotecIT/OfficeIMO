---
title: "Search Across Office and Document Files"
description: "Search a bounded folder or explicit file set across Word, Excel, PowerPoint, PDF, Markdown, email, and other Reader-supported formats."
layout: docs
---

Use Reader search when the question spans formats: find a policy term across reports, spreadsheets, presentations, PDFs, Markdown notes, and mail stores without writing one parser per file type.

## Bound the search

```powershell
$matches = Search-OfficeDocument -Path '.\Evidence' -Recurse `
    -Pattern 'Retention policy' -Extension docx,xlsx,pptx,pdf,md `
    -MaxResults 200 -ThrottleLimit 4
```

Every selected file is searched unless you set `-MaxFiles`. A warning names each limit that left something out and how to raise it. Set `-MaxResults` or `-MaxStoreItems` to `0` for no limit. Extension filters are applied before files consume the document ceiling.

The [search-folder recipe](https://github.com/EvotecIT/OfficeIMO/blob/master/PowerShell/PSWriteOffice/Examples/Reader/Recipe-Reader-SearchFolder.ps1) searches a mixed `.\Documents` folder with one command and selects the useful result fields.

Use `-IncludePageLocations` when page-aware PDF or paged-document results matter. For downstream retrieval or indexing, continue with [chunks and tables](/docs/pswriteoffice/reader-chunks-tables/).
