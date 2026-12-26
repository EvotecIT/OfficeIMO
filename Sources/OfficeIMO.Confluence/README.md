# OfficeIMO.Confluence

`OfficeIMO.Confluence` is a dependency-light Confluence Cloud client with ADF, Markdown, HTML, attachment, dry-run, and managed-section support.

## Install

```sh
dotnet add package OfficeIMO.Confluence
```

```csharp
var session = new ConfluenceSession(
    new ConfluenceBasicCredentialSource(email, apiToken),
    new ConfluenceSessionOptions { SiteUri = new Uri("https://example.atlassian.net/") });

using ConfluenceClient client = session.CreateClient();
ConfluencePage page = await client.GetPageAsync("123", ConfluenceBodyFormat.AtlasDocFormat);
MarkdownDocument markdown = page.ToMarkdown();
ConfluencePageBody body = MarkdownDocument.Parse("# Status").ToConfluence(
    new MarkdownConfluenceExportOptions { Format = ConfluenceBodyFormat.AtlasDocFormat });
```

`page.ToMarkdown()` and `page.ToHtml()` project a page body; `MarkdownDocument.ToConfluence()` and `HtmlConversionDocument.ToConfluence()` create one. Each options type's `OnReport` receives the `AdfConversionReport` with the fidelity diagnostics.

The client uses the Confluence Cloud v2 API for pages. `GetPagesAsync` and `GetAttachmentsAsync` return cursor-based lists, and an update must carry the next version number, so it fails when someone else changed the page. Attachments can be listed, downloaded and uploaded as new versions; uploads use the v1 REST API. Page bodies convert to and from ADF or the storage format. Calls accept cancellation, and `RequestTimeout` limits each request.

Use `ConfluenceClient.PlanCreatePage` and `PlanUpdatePage` for non-executing write previews. `ConfluenceManagedSection.Apply` updates only a stable marker pair and returns before/after SHA-256 hashes. Safe reads retry transient failures; creates, updates, and attachment uploads are not automatically retried after an ambiguous write.

OAuth 2.0 bearer sessions set `ConfluenceSessionOptions.CloudId`; the client then retains the Atlassian gateway prefix for every request:

```csharp
var oauthSession = new ConfluenceSession(
    new ConfluenceBearerCredentialSource(accessToken),
    new ConfluenceSessionOptions {
        SiteUri = new Uri("https://example.atlassian.net/"),
        CloudId = cloudId,
    });
```

Use `PlanDeletePage` before `DeletePageAsync` when a caller needs a reviewable destructive-operation plan. Attachment overloads accepting `Stream` avoid buffering file-sized payloads; caller-owned streams remain open.

Credentials remain caller-owned through `IConfluenceCredentialSource`. The library does not provide a secret store or persist tokens.

## Targets and dependencies

- OfficeIMO dependencies: `OfficeIMO.Adf` and `OfficeIMO.Markdown`.
- External dependencies: `System.Text.Json` on `netstandard2.0` and .NET Framework 4.7.2; no Atlassian SDK.
- License: MIT.

<!-- officeimo-operation-catalog:start -->
## Generated capability summary

This table is generated from the package-neutral OfficeIMO operation catalog. The detailed source contracts remain authoritative for feature-level behavior and limitations.

| Operation | Supported | Partial | Preserved | Rejected | Unsupported | Not applicable |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Convert | 0 | 4 | 0 | 0 | 0 | 0 |

The complete rows for `OfficeIMO.Confluence` are published in the [generated operation contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Compatibility/generated/package-operations.md).
<!-- officeimo-operation-catalog:end -->
