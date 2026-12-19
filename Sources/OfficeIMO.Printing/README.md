# OfficeIMO.Printing

[![nuget version](https://img.shields.io/nuget/v/OfficeIMO.Printing)](https://www.nuget.org/packages/OfficeIMO.Printing)
[![nuget downloads](https://img.shields.io/nuget/dt/OfficeIMO.Printing?label=nuget%20downloads)](https://www.nuget.org/packages/OfficeIMO.Printing)

Print PDF, XPS, PNG and JPEG from .NET on Windows, macOS and Linux, through installed queues or straight to IPP network printers. No PDF reader, print dialog or command-line tool is needed.

## Install

```sh
dotnet add package OfficeIMO.Printing
```

## Quick start

```csharp
using OfficeIMO.Printing;

await new PrintService().PrintAsync(PrintRequest.FromFile("report.pdf"));
```

This prints on the default printer. Name another one, and follow the job until it finishes:

```csharp
using OfficeIMO.Printing;

var printers = new PrintService();
PrintResult result = await printers.PrintAsync(PrintRequest.FromFile("report.pdf", "Office printer"));
PrintJobStatus status = await printers.WaitForJobAsync(result.Submission, TimeSpan.FromMinutes(5));
Console.WriteLine(status.State);
```

## What it does

- **Prints** files, streams and open PDF documents to Windows queues, CUPS queues, and `ipp://` or `ipps://` printer addresses.
- **Lays out sheets** with 1, 2, 4, 6 or 9 pages each, page ranges, odd or even pages, margins, scaling, alignment and grayscale.
- **Sets the printer** up: copies, duplex, paper source, media type, finishing, quality and borderless printing.
- **Previews and checks** the exact sheets and the printer's answer before anything is sent.
- **Follows jobs** with the same states everywhere, and cancels them.
- **Protects the connection** with required encryption, Digest and Basic authentication, and trusted certificate fingerprints.

## Choose layout and settings

```csharp
using OfficeIMO;
using OfficeIMO.Printing;

PrintRequest request = PrintRequest.FromFile("report.pdf", "Office printer");
request.Layout.PageSelector = OfficePageSelector.Parse("1-8");
request.Layout.PagesPerSheet = 2;
request.Delivery.Duplex = PrintDuplex.LongEdge;

PrintResult result = await new PrintService().PrintAsync(request);
foreach (PrintSetting setting in result.Submission.IgnoredSettings)
    Console.WriteLine($"The printer ignored {setting.Kind}: {setting.Requested}");
```

A setting the printer doesn't support is left out and listed in the result. Set `request.Delivery.RequireExactSettings = true` to refuse the job instead.

## Print Word, Excel and other documents

[OfficeIMO.Workflows](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Workflows/README.md#print-a-document) adds extension methods to the same service that print every format OfficeIMO converts to PDF.

## Limits

- Printing to a queue reports that the queue accepted the job. It can't confirm that paper came out.
- Windows queues receive vector XPS for supported pages and sheet images otherwise. Mixed paper sizes and grayscale always use images there.
- Output to a file works only with Windows file printers such as Microsoft Print to PDF.

## Learn more

- The [printing guide](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.printing-guide.md) covers previews, checks, authentication, errors and how documents are delivered.
- [Print documents](https://officeimo.com/docs/tasks/print-documents/) shows the same job in C# and PowerShell.

## Targets and dependencies

- Targets: `netstandard2.0` and `net10.0`, plus `net472` on Windows.
- Dependencies: `OfficeIMO.Core`, `OfficeIMO.Pdf` and `OfficeIMO.Xps`, plus `Microsoft.Bcl.AsyncInterfaces` on .NET Standard and .NET Framework.
- License: MIT.
