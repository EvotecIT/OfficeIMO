---
title: "Redact PDF Content"
description: "Find sensitive text with literal or regex searches, review the plan, remove the content and verify the redacted PDF with OfficeIMO.Pdf."
layout: docs
packages:
  - OfficeIMO.Pdf
cmdlets:
  - Remove-OfficePdfContent
limits: "Scanned pages need a text layer (OCR) before text can be found."
search_terms:
  - redact pdf
  - remove text pdf
  - black out
commands:
  - officeimo pdf redact plan
  - officeimo pdf redact apply
  - officeimo pdf redact verify
verified: 2026-11-14
---

Redaction removes content from the page: the matched text, and optionally the image and vector content underneath it, is deleted from the content stream and the area is painted over. Drawing a black rectangle on top of text is not redaction, because the text stays extractable.

OfficeIMO.Pdf redacts in three steps: **search** builds a reviewable plan, **apply** removes the planned content, and **verification** checks the saved bytes for anything that is still extractable.

## Redact text by literal or pattern

### C#

```csharp
using OfficeIMO.Pdf;

PdfDocument source = PdfDocument.Load("statement.pdf");

PdfRedactionPlan plan = source.Redactions.Search(new PdfRedactionSearchOptions {
    TextSelection = PdfRedactionTextSelection.MatchedGlyphs
}.AddLiteral("Contoso Ltd").AddRegex(@"\b\d{3}-\d{2}-\d{4}\b"));

Console.WriteLine($"{plan.Matches.Count} matches, reviewable: {plan.IsReviewable}");

PdfRedactionApplyResult result = source.Redactions.Apply(plan).ThrowIfUnverified();
source.Save("statement-redacted.pdf");
```

`ThrowIfUnverified` throws when the evidence reports residual or inconclusive matches, so an unverified file is never saved by accident. `MatchedGlyphs` removes only the matched characters; the default removes the whole text block that contains a match. Images and vector artwork under the match are removed as well; set `ContentScope = PdfRedactionContentScope.TextOnly` to keep artwork that does not show the text, such as a letterhead or watermark.

A search also covers form values, bookmarks, document properties, tags and hidden layers, and it looks inside attached Office documents, ZIP archives and PDF files. A file that still holds the text in an attachment is refused; pass `new PdfRedactionApplyOptions { CleanupScope = PdfRedactionCleanupScope.Attachments }` to remove the attachments.

### PowerShell

```powershell
Get-OfficePdfRedactionPlan -Path .\Contracts\MSA-Contoso.pdf -Pattern 'Account: \d+'
Remove-OfficePdfContent -Path .\Contracts\MSA-Contoso.pdf -OutputPath .\Contracts\MSA-Redacted.pdf -Text 'Contoso Ltd'
```

### CLI

The CLI separates planning, reviewed decisions, and application, and writes JSON evidence for each step:

```sh
officeimo pdf redact plan contract.pdf --recipe redaction.recipe.json --evidence contract.plan.json
officeimo pdf redact apply contract.pdf --recipe redaction.recipe.json --decisions contract.decisions.json --output contract-redacted.pdf --evidence contract-redacted.evidence.json
officeimo pdf redact verify contract.pdf --recipe redaction.recipe.json --decisions contract.decisions.json --output contract-redacted.pdf --evidence contract-verify.evidence.json
```

The recipe and decision file formats are described in [PDF workflows in the CLI](/docs/cli/pdf/).

## Redact an area

```csharp
using OfficeIMO.Pdf;

PdfDocument scan = PdfDocument.Load("signed.pdf");
var areas = new[] { new PdfRedactionArea(3, 72, 90, 220, 60, "signature") };

PdfRedactionPlan areaPlan = scan.Redactions.Plan(areas);
foreach (var finding in areaPlan.Findings) Console.WriteLine(finding.Message);

scan.Redactions.Apply(areaPlan).ThrowIfUnverified();
scan.Save("signed-redacted.pdf");
```

An area removes everything it covers, including form fields with their values and scanned pixels. The plan warns when the covered text also appears elsewhere, for example in the title or a bookmark. Search for the text to remove those copies.

The gap in a line keeps the width of the removed text. When the possible values are few and known, such as a short list of names, that width can narrow them down.

## Limit the search

Restrict the search to specific pages, form fields, or case-sensitive matches:

```csharp
using OfficeIMO;
using OfficeIMO.Pdf;

var options = new PdfRedactionSearchOptions { MatchCase = true }.AddLiteral("Internal only");
options.PageSelector = OfficePageSelector.From(1, 2);

PdfRedactionPlan plan = PdfDocument.Load("memo.pdf").Redactions.Search(options);
```
