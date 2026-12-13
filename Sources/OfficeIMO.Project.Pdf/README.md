# OfficeIMO.Project.Pdf

Save Microsoft Project schedules as PDF reports: Gantt charts, timelines, dependency networks, usage tables and resource histograms. `OfficeIMO.Project.Pdf` draws an [OfficeIMO.Project](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Project/README.md) view with vector shapes and searchable text. Microsoft Project is not needed.

## Install

```sh
dotnet add package OfficeIMO.Project.Pdf
```

## Quick start

```csharp
using OfficeIMO.Project;
using OfficeIMO.Project.Pdf;

using var project = ProjectDocument.Load("Delivery.mpp");
project.CreateView().SaveAsPdf("Delivery.pdf");
```

`CreateView()` uses the dates stored in the file. To report calculated dates, pass a schedule:

```csharp
var schedule = project.CalculateSchedule(new ProjectScheduleOptions { CalculateAssignments = true });
schedule.Report.ThrowIfErrors();

var view = project.CreateView(new ProjectViewOptions {
    Kind = ProjectViewKind.ResourceUsage,
    Timescale = ProjectViewTimescale.Week
}, schedule);
var report = view.SaveAsPdf("Usage.pdf");
```

## Methods

| Method | Result |
| --- | --- |
| `view.SaveAsPdf(path or stream, options)` | Writes the PDF and returns the conversion report. Streams stay open. |
| `view.ToPdf(options)` and `view.ToPdf(options, out report)` | Returns an editable `PdfDocument`, for example to add a cover page. |
| `SaveAsPdfAsync`, `ToPdfAsync` | The same work without blocking the caller. |

`ProjectPdfExportOptions` adds `PdfOptions` (metadata, PDF/A, encryption) and `Typography` (fonts) to the shared output options: `LossPolicy`, `FileConflict` and `MaxOutputBytes`. Page size, margins and columns belong to the view: set them on `ProjectViewOptions`.

A report is a picture of the schedule. Set `LossPolicy = OfficeLossPolicy.Fail` to stop when the view already left project data out.

Word, Excel, PowerPoint, HTML and image reports are in [OfficeIMO.Workflows](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Workflows/README.md).

## Targets and dependencies

- Targets: `netstandard2.0` and `net10.0`, plus `net472` on Windows.
- Dependencies: `OfficeIMO.Project`, `OfficeIMO.Pdf` and `OfficeIMO.Core`.
- License: MIT.

<!-- officeimo-operation-catalog:start -->
## Generated capability summary

This table is generated from the package-neutral OfficeIMO operation catalog. The detailed source contracts remain authoritative for feature-level behavior and limitations.

| Operation | Supported | Partial | Preserved | Rejected | Unsupported | Not applicable |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Convert | 0 | 1 | 0 | 0 | 0 | 0 |

The complete rows for `OfficeIMO.Project.Pdf` are published in the [generated operation contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Compatibility/generated/package-operations.md).
<!-- officeimo-operation-catalog:end -->
