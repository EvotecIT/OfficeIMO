---
title: "Merge, Split, and Select PDF Pages"
description: "Merge PDFs, split a PDF into parts, and extract, delete, reorder, rotate, or duplicate pages with OfficeIMO.Pdf, PSWriteOffice, and the officeimo CLI."
layout: docs
packages:
  - OfficeIMO.Pdf
cmdlets:
  - Merge-OfficeDocument
  - Split-OfficeDocument
search_terms:
  - merge pdf
  - split pdf
  - combine pdf
  - extract pages
commands:
  - officeimo workflow assemble
  - officeimo pdf split
  - officeimo pdf extract
verified: 2026-11-14
---

Edits change the loaded document in memory. Save to a new path to keep the original file. Splitting and extracting create separate documents. Page numbers start at 1. Selections such as `1-3,5` and `3,1-2` preserve the requested order.

## Merge PDFs

### C#

```csharp
using OfficeIMO.Pdf;

using var pack = PdfDocument.Load("agenda.pdf");
pack.Append("minutes.pdf");
pack.Append("appendix.pdf");
pack.Save("board-pack.pdf");
```

To merge documents that are already loaded, pass them together:

```csharp
using OfficeIMO.Pdf;

PdfDocument[] parts = Directory.GetFiles("weekly", "*.pdf")
    .Order()
    .Select(path => PdfDocument.Load(path))
    .ToArray();

try {
    if (parts.Length > 0) {
        if (parts.Length > 1) parts[0].Append(parts.Skip(1));
        parts[0].Save("monthly.pdf");
    }
} finally {
    foreach (var part in parts) part.Dispose();
}
```

### PowerShell

```powershell
Merge-OfficeDocument -Path .\agenda.pdf, .\minutes.pdf -OutputPath .\board-pack.pdf -PassThru
```

### CLI

`officeimo workflow assemble` combines PDFs, Office documents, images, and folders into one PDF:

```sh
officeimo workflow assemble agenda.pdf minutes.pdf appendix.pdf --output board-pack.pdf
```

## Split a PDF

### C#

```csharp
using OfficeIMO.Pdf;

PdfDocument pdf = PdfDocument.Load("scans.pdf");

IReadOnlyList<PdfDocument> single = pdf.Pages.Split();       // one document per page
IReadOnlyList<PdfDocument> pairs = pdf.Pages.Split(2);       // two pages per document
for (int i = 0; i < pairs.Count; i++) {
    pairs[i].Save($"record-{i + 1}.pdf");
}
```

### PowerShell

```powershell
Get-ChildItem .\Scans -Filter *.pdf | Split-OfficeDocument -OutputDirectory .\Records -PageCount 2 -NoClobber
Split-OfficeDocument -LiteralPath '.\Manual [final].pdf' -OutputDirectory .\Chapters -ByBookmark
```

Two files with the same name from different folders would produce the same part names. The command refuses them before it writes anything; add `-AutoRename` to number each set, as in `report (1)-1.pdf`.

### CLI

```sh
officeimo pdf split scans.pdf --pages-per-document 2 --output-directory records
```

## Extract, delete, reorder, and rotate pages

### C#

```csharp
using OfficeIMO;
using OfficeIMO.Pdf;

PdfDocument pdf = PdfDocument.Load("packet.pdf");

pdf.Pages.Extract(OfficePageSelector.FromRange(1, 3)).Save("summary.pdf");
// Start with a fresh copy for each independent edit.
void Edit(string output, Action<PdfDocument> change) {
    using var copy = PdfDocument.Load("packet.pdf");
    change(copy);
    copy.Save(output);
}

Edit("without-page-2.pdf", copy => copy.Pages.Remove(OfficePageSelector.From(2)));
Edit("reordered.pdf", copy => copy.Pages.Reorder(OfficePageSelector.From(2, 3, 1)));
Edit("rotated.pdf", copy => copy.Pages.Rotate(90, OfficePageSelector.From(2)));
Edit("with-copy.pdf", copy => copy.Pages.Duplicate(OfficePageSelector.From(1)));
Edit("page-3-first.pdf", copy => copy.Pages.Move(1, OfficePageSelector.From(3)));
```

### PowerShell

```powershell
Copy-OfficePdfPage -Path .\packet.pdf -Page '1-3' -OutputPath .\summary.pdf
Remove-OfficePdfPage -Path .\packet.pdf -Page '4-5' -OutputPath .\packet-clean.pdf -PassThru
Open-OfficePdf .\Report.pdf { Remove-OfficePdfPage -Page last }
```

### CLI

```sh
officeimo pdf extract packet.pdf --pages last,1-3 --output selected.pdf
```
