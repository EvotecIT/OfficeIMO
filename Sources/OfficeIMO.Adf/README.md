# OfficeIMO.Adf

`OfficeIMO.Adf` provides a dependency-light Atlas Document Format model plus conversions through OfficeIMO's Markdown and HTML engines.

```csharp
using OfficeIMO.Adf;
using OfficeIMO.Markdown;

AdfDocument document = AdfDocument.Parse(adfJson);
MarkdownDocument markdown = document.ToMarkdown();
string html = document.ToHtml();

AdfDocument fromMarkdown = MarkdownDocument.Parse("# Status\n\nReady.").ToAdf();
```

`AdfDocument.Load` reads ADF JSON from a file, stream or UTF-8 bytes, and `Parse` takes a string. `Save` writes to a path or stream, or to the file or stream the document was loaded from or created with (`AdfDocument.Create(path)`), and returns an `OfficeConversionReport`; `ToBytes` and `ToJson` return the JSON in memory. A new document starts empty with `AdfDocument.Create()`; add top-level nodes to `Content`.

Unknown ADF nodes, marks, attributes, and extension properties remain in the parsed model and survive JSON round trips. A projection to Markdown or HTML reports unsupported constructs through the `AdfConversionReport` delivered to the options' `OnReport` instead of silently claiming full fidelity.

## Install

```sh
dotnet add package OfficeIMO.Adf
```

## Validate the ADF contract

`Validate()` checks recognized structural relationships while warning about unknown node and mark types. Select `FullSchema` when the caller needs the complete pinned Atlassian schema contract:

```csharp
AdfValidationResult validation = document.Validate(new AdfValidationOptions {
    Profile = AdfValidationProfile.FullSchema,
    MaxSchemaEvaluations = 100000000
}, cancellationToken);
```

The package embeds the unmodified ADF schema from `@atlaskit/adf-schema` 57.6.21. Its [provenance and license notices](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Adf/THIRD-PARTY-NOTICES.md) identify the source and checksum. Validation checks required node/mark properties, attributes, child alternatives, and schema limits without another runtime package. A rule-budget exhaustion returns an invalid result with `ADF_SCHEMA_LIMIT`. Both profiles report invalid graph structure and resource-limit violations without recursing into unsafe graphs.

Schema validity and acceptance by a specific Jira or Confluence API are separate contracts. Product settings and destination capabilities can impose further restrictions.

Use `AdfDestinationPolicy` to record a caller-qualified product/version's supported content nodes and marks:

```csharp
var destination = new AdfValidationOptions {
    Profile = AdfValidationProfile.FullSchema,
    DestinationPolicy = new AdfDestinationPolicy(
        "My integration's qualified destination 2026-10",
        allowedNodeTypes: new[] { "paragraph", "text", "hardBreak", "bulletList", "listItem" },
        allowedMarkTypes: new[] { "strong", "em", "link" })
};
AdfValidationResult supported = document.Validate(destination, cancellationToken);

AdfConversionReport? report = null;
AdfDocument generated = MarkdownDocument.Parse("**Review**").ToAdf(new MarkdownAdfExportOptions {
    DestinationValidation = destination,
    OnReport = delivered => report = (AdfConversionReport)delivered
});
if (report!.HasErrors) {
    // Inspect report.Diagnostics before submitting generated.
}
```

The policy copies its lists and compares names case-sensitively. Null lists leave that category unrestricted; empty lists permit none. Restrictions apply throughout nested content and report up to 1,000 destination errors as `ADF_DESTINATION_NODE` and `ADF_DESTINATION_MARK`. They add to schema checks without rewriting the document. Generated ADF remains inspectable when validation fails, and `Report.ThrowIfLoss()` rejects those errors. `HtmlConversionDocument.ToAdf(HtmlAdfExportOptions)` accepts the same generation options, with the intermediate HTML to Markdown options in `Markdown`.

Caller lists describe the destination capabilities the caller has qualified. They do not prove current Jira or Confluence API acceptance, attribute-specific product rules, permissions, or tenant configuration.

## Bound processing

`AdfProcessingOptions` bounds JSON input, model nodes/marks, nesting, text and output. `AdfLoadOptions` (for `Load` and `Parse`) sets `MaxInputBytes` directly and holds the other limits in `Limits`. `AdfSaveOptions` (for `Save`, `ToBytes` and `ToJson`, which also sets `Indented`) and the conversion options (`AdfMarkdownExportOptions`, `AdfHtmlExportOptions`, `MarkdownAdfExportOptions` and `HtmlAdfExportOptions`) hold the same limits in `Limits`, and `AdfValidationOptions` inherits them. Defaults allow 16 MiB input, 64 node levels, 100,000 nodes/marks, 16 Mi characters of text, 32 MiB JSON output and 32 Mi characters of Markdown/HTML output. Explicit limits support larger trusted documents.

```csharp
AdfDocument bounded = AdfDocument.Parse(adfJson, new AdfLoadOptions { MaxInputBytes = 2 * 1024 * 1024 });
string json = bounded.ToJson(new AdfSaveOptions { Indented = true });
```

Writing and conversion reject limit violations without returning truncated content. Validation reports graph-limit failures as invalid results. Cycles and null nodes/marks are rejected. Markdown object input and resolver results are checked for depth, object count and cycles before recursive rendering. Cancellation is observed during traversal, validation and JSON writing; synchronous Markdown/HTML parsing is checked before and after its calls. Every parse, write, validation and conversion method takes a `CancellationToken`.

Native `content`, `marks` and `attrs` properties retain explicit empty values through JSON round trips. Typed nodes with required content, including empty table rows, emit the required array. The [opt-in schema runner](https://github.com/EvotecIT/OfficeIMO/blob/master/Build/StructuredFormatVerification/README.md) compares native output and both validation profiles against independent pinned validators.

## Project visible content with fidelity evidence

Mentions, emoji, status/date nodes, cards, media, expand/panel/decision containers, nested tasks, and rich table cells have visible projections where the target model can carry them. Merged table cells (`colspan`, `rowspan`) and several header rows are kept in the Markdown model and in HTML in both directions; Markdown text has neither, so it leaves the covered cells empty. A cell merged down from the first header row is shortened and reported. The library uses local labels and metadata and does not fetch card, media, or mention resources.

Known nodes also report attributes, marks, and extension properties omitted or approximated by projection. Inspect the report's `Diagnostics` through `OnReport`, or set `LossPolicy = OfficeLossPolicy.Fail` to reject a lossy result. HTML conversions pass through the Markdown model and always report an approximation, so `Fail` rejects them. Retaining data in native JSON does not make a Markdown or HTML projection lossless.

Adjacent styled text retains its text and marks through Markdown round trips; empty inline HTML comments separate delimiter runs when needed. Standalone Markdown images become external `mediaSingle` nodes. Inline images retain linked alternate text and report lost image semantics. Nested task lists retain hierarchy and completion state.

Markdown-to-ADF conversion uses parent-aware output. Tasks and other blocks that are invalid in their destination context receive a visible fallback with a diagnostic. Task IDs derive from bounded converted task-list content and its source paths, after graph checks. Changing unrelated content at the same source paths does not change task IDs; callers can supply a unique-ID policy:

```csharp
var options = new MarkdownAdfExportOptions {
    LocalIdFactory = path => "document-42:" + path
};
AdfDocument tasks = MarkdownDocument.Parse("- [ ] Review").ToAdf(options);
```

`AdfMarkdownExportOptions.ExtensionResolver` accepts a caller-owned projection for `extension`, `bodiedExtension`, and `inlineExtension` nodes. Returning null uses the ordinary fallback. Inline extension output must be empty or a single paragraph. The resolver's projection is reported separately, and the original native extension payload remains available for JSON writing.

## Targets and dependencies

- OfficeIMO dependencies: `OfficeIMO.Core`, `OfficeIMO.Markdown`, `OfficeIMO.Markdown.Html` and `OfficeIMO.Html`.
- External dependencies: `System.Text.Json` on `netstandard2.0` and .NET Framework 4.7.2; no Atlassian SDK.
- License: MIT.

<!-- officeimo-operation-catalog:start -->
## Generated capability summary

This table is generated from the package-neutral OfficeIMO operation catalog. The detailed source contracts remain authoritative for feature-level behavior and limitations.

| Operation | Supported | Partial | Preserved | Rejected | Unsupported | Not applicable |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Convert | 4 | 0 | 0 | 0 | 0 | 0 |

The complete rows for `OfficeIMO.Adf` are published in the [generated operation contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Compatibility/generated/package-operations.md).
<!-- officeimo-operation-catalog:end -->
