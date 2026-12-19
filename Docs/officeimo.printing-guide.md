# Printing guide

`OfficeIMO.Printing` prints PDF, XPS, PNG and JPEG from .NET to Windows queues, CUPS queues and IPP network printers. `OfficeIMO.Workflows` adds Word, Excel, PowerPoint, HTML, Markdown and every other format OfficeIMO converts to PDF.

```csharp
using OfficeIMO.Printing;

await new PrintService().PrintAsync(PrintRequest.FromFile("report.pdf"));
```

This prints on the default printer, on that printer's own paper. Name another printer with the second argument: an installed queue, or an `ipp://` or `ipps://` address.

```csharp
using OfficeIMO.Printing;

var printers = new PrintService();
PrintResult result = await printers.PrintAsync(PrintRequest.FromFile("report.pdf", "ipps://printer.local/ipp/print"));
PrintJobStatus status = await printers.WaitForJobAsync(result.Submission, TimeSpan.FromMinutes(5));
Console.WriteLine($"Job {status.JobId}: {status.State}");
```

Keep one `PrintService` for the life of the application. It is safe to share between threads and remembers what it learned about each printer.

## Layout and printer settings

Create a `PrintRequest` from a file, a stream or an open PDF to choose the layout and the printer settings:

```csharp
using OfficeIMO;
using OfficeIMO.Pdf;
using OfficeIMO.Printing;

var printers = new PrintService();
PrintRequest request = PrintRequest.FromFile("report.pdf", "Office printer");
request.Layout.PageSelector = OfficePageSelector.Parse("1-8");
request.Layout.PagesPerSheet = 2;
request.Layout.PaperSize = OfficePageSizes.A4;
request.Layout.Margin = OfficeLength.Millimeters(10);
request.Delivery.Duplex = PrintDuplex.LongEdge;
request.Delivery.Copies = 2;

PrintResult result = await printers.PrintAsync(request);
foreach (PrintSetting setting in result.Submission.IgnoredSettings)
    Console.WriteLine($"The printer ignored {setting.Kind}: {setting.Requested}");
```

`Layout.PaperSize` is null by default, which means the printer's own paper. A4 is used when the printer doesn't report one. The job name shown in the queue is the file name unless `Delivery.DocumentName` sets another.

`PagesPerSheet` accepts 1, 2, 4, 6 or 9 pages, row by row. Six-up uses two columns on portrait paper and three on landscape paper. `PageSubset` keeps odd or even document pages after `Pages` is resolved. `Margin` applies to every edge, and `MarginLeft`, `MarginTop`, `MarginRight` and `MarginBottom` override one edge. Margins must leave a positive sheet area and don't remove the printer's own hardware margins.

`ScaleMode = PrintScaleMode.Custom` uses `CustomScalePercent` (1 to 1000) of each page's physical size. `Alignment` anchors the page in its part of the sheet, and overflow is clipped there.

`FromStream` recognizes the document by its contents. Seekable streams are read from the beginning and return to their original position; others are read once. Keep the stream or open document unchanged until preparation finishes. `PdfPassword` opens a protected PDF file or stream.

## Settings a printer doesn't support

Windows queues, CUPS queues and IPP printers treat this the same way. The job prints without the setting, and `PrintSubmission.IgnoredSettings` lists it with a `PrintSettingKind`, the requested value and the value used instead when it is known.

Set `Delivery.RequireExactSettings` to refuse the job instead. Nothing is sent, and the `PrinterException` carries `PrinterFailureReason.UnsupportedSettings` and the `Settings` the printer can't honor.

## Preview and check before printing

`PrepareAsync` reads the document and composes its sheets once, for preview, checking and printing:

```csharp
using OfficeIMO.Printing;

var printers = new PrintService();
PreparedPrint prepared = await printers.PrepareAsync(PrintRequest.FromFile("report.pdf"));
File.WriteAllBytes("sheet-1.png", prepared.Job.RenderSheet(1, dpi: 96).ToBytes());

PrintPreflight check = await prepared.PreflightAsync();
Console.WriteLine($"{check.Destination}: {check.PrintedSides} sides, {check.TotalPhysicalSheets} sheets");
if (check.CanSubmit) await prepared.SubmitAsync();
```

A check never sends the document. IPP printers answer Validate-Job, and Windows asks the driver. A printer that can do neither is compared with its reported capabilities, and `Validation` says which of these happened. The estimated sheets of paper stay null when the printer doesn't report whether it prints on both sides.

`printers.PreflightAsync(request)` does the same in one call.

## Printers and their settings

```csharp
using OfficeIMO.Printing;

var printers = new PrintService();
foreach (PrinterInfo queue in await printers.GetPrintersAsync())
    Console.WriteLine(queue.IsDefault ? queue.Name + " (default)" : queue.Name);

PrinterCapabilities printer = await printers.GetCapabilitiesAsync("Office printer");
Console.WriteLine($"Paper: {printer.DefaultMedia}, duplex: {printer.SupportsDuplex}, color: {printer.SupportsColor}");
```

Capabilities cover media and their sizes, paper sources, duplex, color, copies, resolutions, finishings, qualities, media types, custom and roll size ranges, borderless printing and accepted document formats. Values the printer doesn't report are null.

`Delivery.PaperSourceId` and `Delivery.MediaTypeId` take an `Id` from `PaperSources` and `MediaTypes`. Those identifiers belong to the printer that reported them. `Delivery.Finishings` staples, punches or folds, `Delivery.Quality` picks the print quality and `Delivery.Borderless` prints to the edge of the paper. Paper source, media type and borderless printing need a job that uses one paper size.

`GetPrinterStatusAsync` reports whether a printer is idle, processing or stopped, with reasons such as `media-empty`. `WatchPrinterAsync` follows its changes until you cancel.

## Print Word, Excel, PowerPoint and other formats

Install `OfficeIMO.Workflows` and call `WithConversion()` on the request. PDF and image files still print without conversion.

```csharp
using OfficeIMO;
using OfficeIMO.Printing;
using OfficeIMO.Workflows;

var printers = new PrintService();
PrintResult result = await printers.PrintAsync(PrintRequest.FromFile("proposal.docx")
    .WithConversion(new OfficeConversionOptions { LossPolicy = OfficeLossPolicy.Fail }));
foreach (OfficeDiagnostic note in result.Conversion?.Diagnostics ?? []) Console.WriteLine(note.Message);
```

The same request carries layout and printer settings. Name the format for a stream whose contents don't identify it:

```csharp
using System.Text;
using OfficeIMO;
using OfficeIMO.Printing;
using OfficeIMO.Workflows;

var printers = new PrintService();
using var notes = new MemoryStream(Encoding.UTF8.GetBytes("# Meeting notes"));
PrintRequest request = PrintRequest.FromStream(notes).WithConversion(sourceFormat: OfficeDocumentFormat.Markdown);
request.Layout.PagesPerSheet = 2;
await printers.PrintAsync(request);
```

`ToPrintRequest()` prints an open Word document, workbook or presentation with its unsaved changes. A conversion failure throws `OfficeConversionException` before anything is sent.

## Encryption, credentials and certificates

```csharp
using System.Net;
using OfficeIMO.Printing;

string password = Environment.GetEnvironmentVariable("PRINTER_PASSWORD") ?? "";
var printers = new PrintService(new PrintServiceOptions {
    RequireEncryption = true,
    Credentials = new NetworkCredential("print-service", password)
});
await printers.PrintAsync(PrintRequest.FromFile("payslip.pdf", "ipps://printer.local/ipp/print"));
```

- `RequireEncryption` refuses every call that would reach a printer or a remote CUPS scheduler unencrypted, including status and capability queries. Installed queues stay available, and the operating system decides how it connects them to the device.
- Credentials answer Digest and Basic requests. They are sent only over `ipps://` or to the CUPS scheduler on this computer. `AllowUnencryptedCredentials` also sends them over `ipp://`, where others on the network can read or replay them.
- Printing without credentials to an explicit `ipp://` address works without any option.
- `TrustedCertificateFingerprints` accepts a printer's self-signed certificate by its SHA-256 fingerprint. The error for an untrusted certificate names the fingerprint the printer presented. Check that it belongs to your printer before adding it.

IPP requests refuse redirects, don't use a system proxy and send the operating system's user name.

## Follow and cancel jobs

A `PrintSubmission` means the queue accepted the job, not that paper came out. Pass it to `GetJobAsync`, `WaitForJobAsync`, `WatchJobAsync` or `CancelJobAsync`. Every printer reports the same `PrintJobState` values. `Removed` means the queue no longer knows the job: it finished and was purged, was deleted, or never existed. Canceling a finished job returns its state.

`WatchJobAsync` yields each change and attaches the printer's state, so a job waiting for paper shows why.

## Errors

Every printer failure is a `PrinterException` with a `Reason`:

| Reason | Meaning |
| --- | --- |
| `PrinterNotFound` | The printer doesn't exist, or none was named and there is no default. |
| `Unreachable` | The printer or scheduler didn't answer. |
| `Rejected` | The printer refused the request. `IppStatusCode` has its answer. |
| `AuthenticationRequired` | Credentials are missing or were refused. |
| `EncryptionRequired` | The call or its credentials would have crossed an unencrypted connection. |
| `CertificateNotTrusted` | The printer's certificate isn't trusted. |
| `UnsupportedSettings` | `RequireExactSettings` is set and the printer can't honor `Settings`. |
| `UnsupportedDocument` | The document is damaged, over a size limit or in an unsupported format, or the printer accepts none of the formats it can be sent in. |
| `DeliveryUncertain` | Delivery was interrupted after it began. Check the queue before printing again, because some pages may have printed. |
| `Failed` | Anything else the printer, driver or scheduler reported. |

A missing file throws `FileNotFoundException`, and a PDF that needs a password throws `OfficePasswordException`, as when you open the document yourself.

Only `DeliveryUncertain` can leave a job behind. After any other failure nothing was printed.

## How documents reach the printer

Sheets are composed as vector PDF, so text and line art keep the printer's full resolution. `PrintResult.ContentKind` is `Raster` when that isn't possible: the PDF allows printing but not page reuse, permits only low-quality printing, uses layers, or has printed annotations without an appearance. `Diagnostics` gives the reason. PDF printing permissions are always enforced.

- **IPP printers** receive PDF when they accept it. Otherwise they receive PWG raster, Apple raster or PCLm, in that order, streamed while the sheets render.
- **CUPS queues** on macOS and Linux are reached over IPP at the local scheduler and handled like IPP printers. The job goes through `lp` when the scheduler can't be reached that way.
- **Windows queues** receive an XPS package when the job uses one paper size, the driver makes the copies and the pages hold supported shapes and text outlines. Other jobs are sent as sheet images at the device resolution, up to `MaxRasterDpi`.
- **Direct delivery** is optional for Windows queues. With `Delivery.PreferDirectDelivery`, the PDF goes straight to the printer over `ipps://` when the printer answers there, accepts PDF and supports the requested settings. Otherwise the job uses the queue. A job sent directly doesn't appear in the Windows queue, and the receipt names the printer address.

`PrintSubmission.DeliveryFormat` says which format was sent. Windows file printers such as Microsoft Print to PDF need `Delivery.OutputFilePath` with a new local file; no other printer accepts one.

Grayscale jobs go to IPP printers as PDF when the printer offers monochrome conversion, which is fast and keeps text sharp. Its light fills and grays can differ from the preview. Set `Delivery.RasterizeGrayscale` to send exactly the previewed gray sheets.

`PrintRequest.JobOptions` limits the sheet count (10,000), the composed content (256 MiB), the resolution of sheets that must be images and the pixels in one image.

## Compose sheets without printing

`PrintPlan.Create(document, layout)` returns the placement of every page without rendering. `PrintJob.Create(document, layout)` composes the sheets: `OpenContent()` returns them as a PDF and `RenderSheet` draws one. Pass the job to `IPrintService.SubmitAsync` to print it.

## Command line and PowerShell

```powershell
Send-OfficePrintJob -Path .\report.pdf
Test-OfficePrintJob -Path .\report.pdf -PrinterName 'Office printer' -Duplex LongEdge -RequireExactSettings
```

```shell
officeimo workflow print report.pdf
officeimo workflow print report.pdf --printer "Office printer" --duplex long --preflight
```

The [command-line reference](../Sources/OfficeIMO.Tool/README.md#file-batches-and-printing) and the [PowerShell task page](https://officeimo.com/docs/tasks/print-documents/) list the options.
