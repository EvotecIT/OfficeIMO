# OfficeIMO.Reader.Project

Read Microsoft Project schedules as tables of stored values. The adapter opens
MPP and document MPT generations 8, 9, 12 and 14 and MPX 4 with the
[Project engine](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Project/SUPPORT.md).

Install the adapter with `dotnet add package OfficeIMO.Reader.Project`.

```csharp
using OfficeIMO.Reader;
using OfficeIMO.Reader.Project;

var reader = new OfficeDocumentReaderBuilder().AddProjectHandler().Build();
var result = reader.ReadDocument("Delivery.mpp");
foreach (var chunk in result.Chunks)
    Console.WriteLine(chunk.Text);
```

The first table identifies the format, producer version when recorded, native
edit profile and counts. The same file metadata is available in Reader results,
CLI inspection and MCP inspection. The producer version is a claim in the file.
The read-only adapter skips reconstruction. Use `AssessSave` on an editable
document to check the proposed changes.

Task rows include parent UIDs,
stored dates, progress and plain notes. Assignment rows link task and resource
UIDs and report work in minutes or material quantity in its own column. Dates have no assumed
time zone. Empty cells indicate missing values. The project summary, empty rows
and placeholder assignments are excluded.

The adapter uses read-only untrusted input limits, including a 16 MiB ceiling.
Use `ReaderOptions.MaxInputBytes` to lower it and `MaxTableRows` to reduce the
default 200-row batches. For a named Project file, the ceiling applies before
content detection, even with `PreferContent`. Give a mislabeled file its correct
extension. For unnamed streams, the registered limit applies during buffering
when the detection prefix identifies a Project container. If the directory is
outside the prefix, the general Reader budget governs buffering until detection.
Set `MaxInputBytes` to cap buffering independently of detection. No schedule calculation, external project loading or
macro execution takes place. For Project XML, typed editing and native
preservation use `OfficeIMO.Project` directly.
