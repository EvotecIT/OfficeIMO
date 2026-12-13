# OfficeIMO.Html.Rtf

`OfficeIMO.Html.Rtf` provides the optional semantic bridge between `HtmlConversionDocument` and `RtfDocument`. Plain HTML and plain RTF applications remain independent.

```powershell
dotnet add package OfficeIMO.Html.Rtf
```

The public APIs remain in the familiar `OfficeIMO.Html` namespace:

```csharp
using OfficeIMO;
using OfficeIMO.Html;
using OfficeIMO.Drawing;
using OfficeIMO.Rtf;

HtmlConversionDocument html = HtmlConversionDocument.Parse(
    "<p>Hello <strong>RTF</strong></p>");
RtfDocument rtf = html.ToRtf();

var options = new RtfHtmlExportOptions { LossPolicy = OfficeLossPolicy.Fail };
OfficeConversionReport report = null!;
options.OnReport = r => report = r;
string roundTrip = rtf.ToHtml(options);
```

For a page meant for print review, select the print profile and a style:

```csharp
string reviewHtml = rtf.ToHtml(
    new RtfHtmlExportOptions { ExportProfile = RtfHtmlExportProfile.PrintReview, Style = OfficeVisualThemeKind.Report });
```

The default options publish untrusted RTF safely: a complete, styled page without private metadata or embedded images, and only web and mail links. Set `ImageExportMode = OfficeImageExportMode.Embedded` to include images. `CreateRoundTripProfile()` emits a complete HTML document with trusted private metadata and embedded payloads for editable HTML/RTF workflows. The document shell retains resource tables and document-level settings; set `DocumentOutput.Shell = OfficeHtmlShell.Fragment` when the consumer requires a fragment. No profile enables script execution or remote browser behavior. `DocumentOutput` also sets the title, language, stylesheet delivery and newlines. Conversion results retain per-construct preserved, simplified, omitted, and rejected diagnostics.

The bridge preserves supported structure and reports approximation or loss. Native RTF editing and exact unchanged-source preservation remain in `OfficeIMO.Rtf`.

Bounded, single-surface positioned and floating HTML regions map to editable page-anchored RTF paragraph frames with native size, offsets, wrap controls, and solid backgrounds. Repeated or fragmented paged regions stay in semantic flow; background image layers, shadows, and stacking metadata without an RTF frame equivalent are diagnosed. Set `HtmlRtfExportOptions.ImportEditableLayoutRegions = false` to retain semantic flow only.

Dependency footprint: `OfficeIMO.Core`, `OfficeIMO.Html`, and `OfficeIMO.Rtf`.

## ARIA tables and stylesheet diagnostics

Structurally supported ARIA tables become native editable RTF tables, including spans bounded to their row groups. Unsupported structures remain in text flow with an approximation diagnostic. Source-node/depth limits are checked before synthetic native elements are introduced. Active embedded stylesheets and applicable external stylesheet links that the RTF importer does not apply are reported as loss; inline styling remains available.

Ordinary HTML tables with unspecified column widths fit their default grid to the page text area or containing table cell. Authored preferred widths and private RTF round-trip boundaries are preserved.

Unstyled images larger than the effective document, section, or table-cell text area are reduced
proportionally, using embedded image DPI (96 DPI when absent). The default text area
is 6 inches wide by 9 inches high. Explicit image
dimensions are preserved. The result reports `HtmlRtfImageFittedToPage` or
`HtmlRtfImageFittedToCell` when fitting changes an image. Imported HTML table rows stay together; explicit RTF round-trip
metadata preserves rows that allow splitting, including identifiable older exports.
Legacy fragments with no RTF metadata or document wrapper follow ordinary HTML row defaults.

<!-- officeimo-operation-catalog:start -->
## Generated capability summary

This table is generated from the package-neutral OfficeIMO operation catalog. The detailed source contracts remain authoritative for feature-level behavior and limitations.

| Operation | Supported | Partial | Preserved | Rejected | Unsupported | Not applicable |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Convert | 2 | 0 | 0 | 0 | 0 | 0 |

The complete rows for `OfficeIMO.Html.Rtf` are published in the [generated operation contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Compatibility/generated/package-operations.md).
<!-- officeimo-operation-catalog:end -->
