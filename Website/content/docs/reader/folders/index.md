---
title: Read Whole Folders
description: "Read every supported document in a folder tree with file, size and traversal limits, and collect per-file results with OfficeIMO.Reader."
order: 58
packages:
  - OfficeIMO.Reader.Core
cmdlets:
  - Read-OfficeDocument
limits: "Filtering is by extension; there are no glob patterns. A folder has no file limit by default; set `MaxFiles` and `MaxTotalBytes` to bound a run."
search_terms:
  - read folder
  - batch extract
  - index documents
commands:
  - officeimo reader folder
verified: 2026-11-14
---

Folder reading walks a directory, skips files without a registered handler, and reads the rest. You can limit the number of files, the total bytes and the entries visited. Each file reports whether it was parsed and any warnings, so one damaged file does not stop the run.

## Read a folder into chunks

### C#

```csharp
using OfficeIMO.Reader;
using OfficeIMO.Reader.Markdown;
using OfficeIMO.Reader.Pdf;
using OfficeIMO.Reader.Word;

OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
    .AddWordHandler()
    .AddPdfHandler()
    .AddMarkdownHandler()
    .MaxConcurrentReads(4)
    .Build();

ReaderIngestResult result = reader.ReadFolderDetailed(
    folderPath: "Knowledge",
    folderOptions: new ReaderFolderOptions {
        Recurse = true,
        Extensions = new[] { ".docx", ".pdf", ".md" }
    },
    options: ReaderOptions.CreateSafeIngestion(),
    includeChunks: true);

Console.WriteLine($"{result.FilesParsed} of {result.FilesScanned} files, {result.ChunksProduced} chunks");
foreach (ReaderIngestFileResult file in result.Files.Where(f => !f.Parsed)) {
    Console.WriteLine($"Skipped {file.Path}: {string.Join("; ", file.Warnings)}");
}
```

To process chunks as they are produced instead of collecting them, use `reader.EnumerateFolder(...)`, which yields `ReaderChunk` values one file at a time.

### PowerShell

```powershell
$result = Read-OfficeDocument -As Ingest -Path .\Knowledge -Recurse `
    -Extension docx,pdf,md -MaxTotalBytes 2GB
```

### CLI

Write one Markdown or JSON file per input document:

```sh
officeimo reader folder ./Knowledge --output-directory ./knowledge-md --target markdown --concurrency 4
officeimo reader folder ./Knowledge --output-directory ./knowledge-json --target json --no-recursive
```
