# OfficeIMO.Word.GoogleDocs - Word and Google Docs translation

[![nuget version](https://img.shields.io/nuget/v/OfficeIMO.Word.GoogleDocs)](https://www.nuget.org/packages/OfficeIMO.Word.GoogleDocs)
[![nuget downloads](https://img.shields.io/nuget/dt/OfficeIMO.Word.GoogleDocs?label=nuget%20downloads)](https://www.nuget.org/packages/OfficeIMO.Word.GoogleDocs)

`OfficeIMO.Word.GoogleDocs` provides bidirectional Word and Google Docs translation with tab-aware authoring, revision-guarded replacement, fidelity preflight, native import, and Drive DOCX fallback.

## Install

```powershell
dotnet add package OfficeIMO.Word.GoogleDocs
```

## Quick start

```csharp
using OfficeIMO.GoogleWorkspace;
using OfficeIMO.Word;
using OfficeIMO.Word.GoogleDocs;

using var document = WordDocument.Create("proposal.docx");
document.AddParagraph("Quarterly business review").Style(WordParagraphStyle.Heading1);
document.AddParagraph("Highlights and next steps.");

var receipts = new List<GoogleWorkspaceOperationReceipt>();
var sessionOptions = new GoogleWorkspaceSessionOptions {
    ExpectedAccount = "service-account@project.iam.gserviceaccount.com",
    DefaultFolderId = "documents-folder-id",
    OperationReceiptSink = receipts.Add,
};
sessionOptions.OperationPolicyProvider = context => new GoogleWorkspaceOperationPolicy(
    sessionOptions.ExpectedAccount!, context.RequiredScopes, context.Target,
    context.RevisionPreconditionKind switch {
        GoogleWorkspaceRevisionPreconditionKind.ResourceAbsentCreate => GoogleWorkspaceOperationPolicy.ResourceAbsentForCreateRevision,
        GoogleWorkspaceRevisionPreconditionKind.PayloadRevision => context.AdapterExpectedRevision!,
        GoogleWorkspaceRevisionPreconditionKind.ResumableSessionState => context.AdapterExpectedRevision!,
        GoogleWorkspaceRevisionPreconditionKind.Unavailable => GoogleWorkspaceOperationPolicy.ExplicitlyUnversionedRevision("API exposes no conditional revision"),
        _ => "\"observed-google-etag\"",
    }, context.MaxRetryCount, context.MaxRetryElapsedTime, context.RateLimitPolicy,
    GoogleWorkspaceDataLossDecision.RejectPotentialLoss);
var session = new GoogleWorkspaceSession(
    GoogleServiceAccountCredentialSource.FromFile("service-account.json", sessionOptions),
    sessionOptions);

var options = new GoogleDocsSaveOptions {
    Title = "Quarterly business review"
};

var plan = document.BuildGoogleDocsPlan(options);
var result = await document.ExportToGoogleDocsAsync(session, options);

Console.WriteLine(result.DocumentId);
Console.WriteLine(result.WebViewLink);
```

## What it does

- Builds a translation plan before network export.
- Exports to a new Google Docs document or replaces an existing document through `Location.ExistingFileId`.
- Imports through native Docs resources or Drive-exported DOCX.
- `GoogleDocsDiffPlanner` compares a document with its Google copy, optionally against a checkpoint from an earlier sync.
- Handles document tabs explicitly and requires observed revision evidence before replacing an existing document.
- Replaces selected/all tab bodies and stale headers, footers, named ranges, and related segments according to the chosen reset policy.
- Executes comments through Drive, and flatten or rasterize fallbacks where configured.

## Rasterized content

Content set to `UnsupportedFeatureMode.Rasterize` is added as PNG images of the document's pages. The package does not render pages itself: set `GoogleDocsSaveOptions.PageRenderer`, usually with the `OfficeIMO.Word.Pdf` package. Without a renderer, the plan reports the content as an error and export stops before anything is sent to Google.

```csharp
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.GoogleWorkspace;
using OfficeIMO.Word;
using OfficeIMO.Word.GoogleDocs;
using OfficeIMO.Word.Pdf;

var options = new GoogleDocsSaveOptions {
    InlineImageMode = GoogleDocsInlineImageMode.TemporaryPublicDriveLease,
    PageRenderer = (document, token) => document.ToImages(new WordImageExportOptions { Format = OfficeImageExportFormat.Png, MaxOutputs = 100 }, token),
};
options.UnsupportedFeatures.Charts = UnsupportedFeatureMode.Rasterize;
```
- Uses session-level default Drive and folder placement.
- Preserves retry, warning, and failure detail through `TranslationReport`.
- Throws Google Workspace export exceptions that retain failure category and diagnostics.

## Boundaries

- Word document modeling belongs in `OfficeIMO.Word`.
- Credentials, sessions, retry, Drive placement, and report primitives belong in `OfficeIMO.GoogleWorkspace`.
- This package owns Word/Google Docs mapping, import, safe replacement, and format-specific diff planning.

## Targets and license

- Targets: `netstandard2.0`, `net10.0`, plus `net472` on Windows.
- License: MIT.
- Repository: [EvotecIT/OfficeIMO](https://github.com/EvotecIT/OfficeIMO)

## Dependency footprint

- **External:** `System.Text.Json` plus platform HTTP/cryptography through `OfficeIMO.GoogleWorkspace`; no Google client SDK.
- **OfficeIMO:** `OfficeIMO.Word` and `OfficeIMO.GoogleWorkspace` own the document model, session, translation plan, and reports.

See the [complete OfficeIMO package map](https://github.com/EvotecIT/OfficeIMO/blob/master/README.md) for related formats and conversion paths.

<!-- officeimo-operation-catalog:start -->
## Generated capability summary

This table is generated from the package-neutral OfficeIMO operation catalog. The detailed source contracts remain authoritative for feature-level behavior and limitations.

| Operation | Supported | Partial | Preserved | Rejected | Unsupported | Not applicable |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Convert | 2 | 0 | 0 | 0 | 0 | 0 |

The complete rows for `OfficeIMO.Word.GoogleDocs` are published in the [generated operation contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Compatibility/generated/package-operations.md).
<!-- officeimo-operation-catalog:end -->
