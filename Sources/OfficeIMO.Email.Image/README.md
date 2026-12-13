# OfficeIMO.Email.Image

`OfficeIMO.Email.Image` renders `EmailDocument` messages and inline MIME resources through the shared OfficeIMO HTML pipeline, as images or as a styled PDF.

```powershell
dotnet add package OfficeIMO.Email.Image
```

The public APIs remain in the `OfficeIMO.Email` namespace:

```csharp
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Email;
using OfficeIMO.Html;

EmailDocument message = EmailDocument.Load("message.eml");
var imageOptions1 = new EmailImageExportOptions();
imageOptions1.Mode = HtmlRenderMode.Paged;
imageOptions1.Format = OfficeImageExportFormat.Png;
OfficeConversionReport pages = message.SaveAsImages("message-pages", imageOptions1);
```

The renderer consumes `OfficeIMO.Email.Html` for the same body selection, untrusted sanitization, remote-resource policy, and CID/Content-Location resolution used by Reader. It can convert an RTF body when HTML is absent and safely encodes plain text as the final fallback. Rendering limits, page selection, and diagnostics come from the shared HTML renderer.

Inline MIME resources use the renderer's resource limits: `MaxResourceCount`, `MaxResourceBytes` and `MaxTotalResourceBytes` bound the number, individual size and total size of resource reads. Network references in the body are kept only when `ResourceResolver` is set, and only those `ResourceUrlPolicy` admits reach it.

Keeping this capability separate prevents MIME-only applications from acquiring AngleSharp, CSS layout, and the RTF bridge.

Dependency footprint: `OfficeIMO.Core`, `OfficeIMO.Email`, `OfficeIMO.Email.Html`, `OfficeIMO.Html`, and `OfficeIMO.Html.Pdf`.

## Styled PDF

`SaveAsPdfAsync` renders the same message layout to PDF through `OfficeIMO.Html.Pdf`: a header block with subject, sender, To and Cc recipients and date, the selected body, inline MIME images and a list of file attachments with their content type and size. Inline body resources, hidden parts and contact photos are not listed as attachments.

```csharp
using OfficeIMO;
using OfficeIMO.Email;

EmailDocument message = EmailDocument.Load("message.msg");
await using FileStream pdf = File.Create("message.pdf");
OfficeConversionReport report = await message.SaveAsPdfAsync(pdf, new EmailPdfExportOptions {
    IncludeAttachmentList = true
});
```

`EmailPdfExportOptions.HtmlPdfOptions` carries the page, font, resource and PDF settings of the HTML renderer. Body projection findings, such as an RTF-only body, are reported with the rendering findings; `LossPolicy = OfficeLossPolicy.Fail` rejects them before output is written. `OfficeConverter` uses this renderer for the `email-pdf` route.

`SaveAsImages(folder, options)` and its async form return `OfficeConversionReport`. The options carry the output format, page selection (`PageSelector`), deadlines, resource limits and file conflict policy. Use the `ToImages` consumer overloads to process each image with its sequence metadata and diagnostics.

<!-- officeimo-operation-catalog:start -->
## Generated capability summary

This table is generated from the package-neutral OfficeIMO operation catalog. The detailed source contracts remain authoritative for feature-level behavior and limitations.

| Operation | Supported | Partial | Preserved | Rejected | Unsupported | Not applicable |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Export | 0 | 5 | 0 | 0 | 0 | 0 |

The complete rows for `OfficeIMO.Email.Image` are published in the [generated operation contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Compatibility/generated/package-operations.md).
<!-- officeimo-operation-catalog:end -->
