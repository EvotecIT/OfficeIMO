---
title: "Track Changes and Compare Word Documents"
description: "Add and read comments and tracked changes, accept or reject revisions by author or type, compare two DOCX versions, and create a redline document."
order: 18
packages:
  - OfficeIMO.Word
cmdlets:
  - Get-OfficeWordReview
  - Resolve-OfficeWordRevision
  - New-OfficeWordRevisionFilter
  - Compare-OfficeDocument
  - New-OfficeWordComparisonOptions
limits: Newer review extensions that OfficeIMO detects but does not parse are kept in the file and listed in UnsupportedMetadata rather than exposed in the review model.
search_terms:
  - track changes
  - word comments
  - compare docx
  - redline
  - accept revisions
verified: 2026-11-14
---

`OfficeIMO.Word` reads the review state of a document without changing it: comments, replies, resolved state, the text they point at, and tracked insertions, deletions, and moves. It can accept or reject revisions selectively, and compare two versions either as structured findings for code or as a redline document for people.

## Add comments and turn on track changes

### C#

```csharp
using OfficeIMO.Word;

using WordDocument document = WordDocument.Create("proposal.docx");

WordParagraph scope = document.AddParagraph("The project covers 12 sites.");
scope.AddComment("Confirm the site count with operations.", "Alice Smith", "AS");

document.TrackChanges = true;
document.Save();
```

## Read comments and tracked changes

`InspectReview` returns a `WordReviewReport` snapshot with comments, comment threads and revisions; pass accept/reject operation reports to include them, and use `ToJson()` or `ToMarkdown()` to export it. Keep `UnsupportedMetadata` in mind: it lists review data in the file that the model does not map.

### C#

```csharp
using OfficeIMO.Word;

using WordDocument document = WordDocument.Load("proposal-reviewed.docx");
WordReviewReport review = document.InspectReview();

Console.WriteLine($"{review.CommentCount} comments, {review.UnresolvedCommentCount} open, {review.RevisionCount} revisions");
foreach (WordCommentInfo comment in review.Comments) {
    Console.WriteLine($"{comment.Author}: {comment.Text} (on \"{comment.TargetText}\")");
}
```

### PowerShell

```powershell
Get-OfficeWordReview -Path .\proposal-reviewed.docx
```

## Accept or reject tracked changes

Accept or reject everything, or pass a `WordRevisionFilter` to limit the operation by author, revision type, date, or location. The filtered overload returns a report of what changed.

Every part that can hold tracked changes is covered: the body, headers and footers, footnotes and endnotes, comments, style definitions (including table style conditional formatting), and numbering definitions. Accepting keeps the current text and properties; rejecting restores what the change recorded. Paragraph marks, table rows and cells, section properties, moves and custom XML markup are resolved the way Word resolves them: rejecting an inserted paragraph mark or accepting a deleted one joins the paragraph with the next, and an inserted row that is rejected (or a deleted row that is accepted) is removed.

### C#

```csharp
using OfficeIMO.Word;

using WordDocument document = WordDocument.Load("contract-draft.docx");

WordRevisionOperationReport report = document.AcceptRevisions(new WordRevisionFilter { Author = "Legal" });
Console.WriteLine(report);

document.RejectRevisions(new WordRevisionFilter { Author = "External reviewer" });
document.Save("contract-clean.docx");
```

### PowerShell

```powershell
$filter = New-OfficeWordRevisionFilter -Author 'Legal'
Resolve-OfficeWordRevision -Path .\contract-draft.docx -OutputPath .\contract-clean.docx -Action Accept -Filter $filter
```

## Compare two versions

`WordDocumentComparer.Compare` compares text and order, tables, images, formatting, fields, content controls, bookmarks, hyperlinks, lists, comments, and revisions. Each finding has a stable code, a location, and the old and new text, which suits CI checks and audit reports.

### C#

```csharp
using OfficeIMO.Word;

WordComparisonResult result = WordDocumentComparer.Compare("policy-v1.docx", "policy-v2.docx");

foreach (WordComparisonFinding finding in result.Findings) {
    Console.WriteLine($"{finding.ChangeKind} at {finding.DetailedLocation}: {finding.Message}");
}
File.WriteAllText("policy-changes.md", result.ToMarkdown());
```

### PowerShell

```powershell
$options = New-OfficeWordComparisonOptions -IgnoreWhitespace -NoVolatileMetadata
Compare-OfficeDocument -ReferencePath .\policy-v1.docx -DifferencePath .\policy-v2.docx -Options $options
```

## Write the differences as tracked changes

Give `Compare` an output path and it also writes a DOCX for reviewers who work in Word, like Word's own Compare. By default it copies the new version and applies the differences to it as tracked changes. Inside a changed paragraph only the changed words are marked, each keeping the formatting of the run it came from, and a formatting change on unchanged words is recorded as a formatting revision. Whole inserted or deleted paragraphs carry their paragraph marks, so accepting or rejecting everything leaves no empty paragraphs behind. Paragraphs with fields, hyperlinks or equations keep that structure on both sides, a changed hyperlink address is tracked where the link is, and a paragraph moved elsewhere is shown as a move, as Word shows it (`DetectMoves`, `-NoMoves` to turn it off). Headers, footers, footnotes and endnotes are compared too. When the target has no header or footer where the source has one, or no counterpart for a source note, the source content is written as deleted text in a header, footer or note of its own, so rejecting everything restores it. Each section gets the revisions for its own header and footer, also when several sections have identical ones. A first-page or even-page header shows only where the target's section settings show that kind; changes to those settings aren't tracked. Nothing is added to the document: comment, revision, bookmark, list and field differences are listed in the comparison result. Changed shapes appear as tracked text rather than as drawing revisions, so rejecting them doesn't restore the original drawing; `result.Limitations` then includes `redline-shape-in-place-text-fallback`. `WordComparisonOutputMode.Report` writes a review document with a summary, a findings table, and tracked snippets instead.

### C#

```csharp
using OfficeIMO.Word;

WordComparisonResult result = WordDocumentComparer.Compare(
    "policy-v1.docx", "policy-v2.docx", "policy-compared.docx",
    new WordComparisonOptions { RevisionAuthor = "Policy review" });
Console.WriteLine($"{result.Findings.Count} differences");
```

### PowerShell

```powershell
Compare-OfficeDocument -ReferencePath .\policy-v1.docx -DifferencePath .\policy-v2.docx -OutputPath .\policy-compared.docx
```
