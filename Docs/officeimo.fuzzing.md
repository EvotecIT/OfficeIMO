# Parser fuzzing

OfficeIMO reads files that usually come from someone else, so every reader that takes untrusted bytes has a fuzz
target. The harness lives in `Sources/OfficeIMO.Fuzzing`. It is a build-only console project: it is never packed,
never part of `dotnet test`, and fuzzing never runs on pull requests.

## Contract

Each target calls the public load path for one format and lets the reader do its normal work (page enumeration,
text extraction, rendering the first page, reading every archive member or mail item). Malformed input may be
rejected with:

- `InvalidDataException`;
- `XmlException` for malformed XML in XML-based formats;
- `NotSupportedException` for a feature or variant the reader does not support;
- an exception type declared by OfficeIMO (corruption, format, limit and password exceptions);
- `CryptographicException` when an encrypted legacy file is opened without the right password;
- an `IOException` that only wraps one of the above with context (the Excel package loader does this).

Anything else is a defect: `NullReferenceException`, `IndexOutOfRangeException`, `ArgumentException`,
`OverflowException`, `KeyNotFoundException`, a bare `InvalidOperationException`, a hang past the time limit, running
out of the memory cap, or a process crash such as a stack overflow. `ContractExceptions.cs` holds the rule.

## Targets

| Target | Entry point |
| --- | --- |
| `docx`, `xlsx`, `pptx` | `WordDocument.Load`, `ExcelDocument.Load`, `PowerPointDocument.Load` on Open XML packages |
| `doc`, `xls`, `ppt` | The same `Load` methods on legacy compound files |
| `pdf-load`, `pdf-text`, `pdf-render` | `PdfDocument.Load` with page enumeration, `ExtractText`, `Render.Pages` for page 1 |
| `rtf` | `RtfDocument.Load` |
| `eml`, `msg` | `EmailDocument.Load` |
| `pst` | `EmailStoreSession.Open`, then the first 32 items; an item whose reference no longer resolves (`KeyNotFoundException` from `ReadItem`) is skipped, as mailbox migration and search do |
| `mbox` | `EmailMailbox.Load` |
| `zip`, `7z`, `rar`, `tar`, `cab-cpio-ar` | `ArchiveInspector.Open`, then up to 64 members |
| `gzip`, `zstd`, `xz`, `bzip2`, `lz4` | The `*Archive.Decompress` methods (`xz` also covers lzip) |
| `html`, `markdown` | `HtmlConversionDocument.Parse`, `MarkdownDocument.Parse` with HTML rendering |
| `epub`, `odf`, `onenote`, `visio` | `EpubDocument.Load`, `OdfDocument.Load`, `OneNoteSection.Load`, `VisioDocument.Load` |

`dotnet OfficeIMO.Fuzzing.dll list` prints the same list.

## Running

`Build/Fuzzing/Invoke-Fuzzing.ps1` publishes the harness, instruments the OfficeIMO engine assemblies with
SharpFuzz (`SharpFuzz.CommandLine` 2.3.0, installed into the output folder), builds seed corpora and runs every
selected target for a time budget. Corpora, queues and findings go under `-OutputPath`, which must be outside the
repository.

```powershell
./Build/Fuzzing/Invoke-Fuzzing.ps1 -OutputPath ~/fuzz/officeimo -Seconds 600 -Parallel 4
./Build/Fuzzing/Invoke-Fuzzing.ps1 -OutputPath ~/fuzz/officeimo -Target pdf-load,pdf-render -Seconds 3600 -SkipBuild
```

Two engines are available:

- `Local` (default, any OS): an in-process coverage-guided fuzzer in the harness. It reads SharpFuzz coverage,
  mutates and splices inputs, and saves every input that raises a defect, with a `.txt` report. A hang or a process
  crash saves the running input and the target restarts for the rest of its budget. The managed heap is capped with
  `-MemoryLimitMB` (default 2048).
- `LibFuzzer` (Linux): pass `-LibFuzzerDotnet` with a `libfuzzer-dotnet` binary built with
  `clang -fsanitize=fuzzer` from [libfuzzer-dotnet](https://github.com/Metalnem/libfuzzer-dotnet) at commit
  `bd39d4e88d715ab460a929943645be2a186cde52`.

Seeds come from the repository's own fixtures (matched by extension, smallest first) plus small generated inputs
for formats without fixtures (MSG, PST, mbox, EPUB). Only files already in the repository are used, so no outside
corpus or licence is involved.

To look at a finding:

```powershell
dotnet <output>/bin/OfficeIMO.Fuzzing.dll repro xls <output>/findings/xls/crash-....bin
dotnet <output>/bin/OfficeIMO.Fuzzing.dll minimize xls <input> <output> 300
```

`minimize` removes chunks while the input still fails the same way, then zeroes every chunk the failure does not
need. Container formats keep their offsets, and the result compresses to a small regression fixture.

The **Parser fuzzing** workflow (`.github/workflows/parser-fuzzing.yml`) runs the same script on demand
(`workflow_dispatch` only) with a target list, a per-target budget and the engine, and uploads the findings as an
artifact.

`Build/Fuzzing/oss-fuzz` holds a `project.yaml`, `Dockerfile` and `build.sh` in the layout OSS-Fuzz expects. It
builds a self-contained harness, instruments the engines and emits one `officeimo_<target>` fuzzer with a seed
corpus per target.

## Results

All 30 targets ran for 4 minutes each, then the formats with the most code behind them ran longer:

| Targets | Budget per target |
| --- | --- |
| all 30 | 4 minutes |
| `pdf-load`, `pdf-text`, `pdf-render`, `doc`, `xls`, `ppt`, `eml`, `msg`, `pst`, `mbox`, every archive and decoder target | 30 minutes |
| `docx`, `xlsx`, `pptx`, `rtf`, `html`, `markdown`, `epub`, `odf`, `onenote`, `visio` | 15 minutes |

The defects found, grouped by cause. Each group has a regression test, most with the minimized input as a fixture
(`Sources/OfficeIMO.TestAssets/Documents/Fuzzing`, `Sources/OfficeIMO.Email.Tests/Fixtures/Pst`,
`Sources/OfficeIMO.OneNote.Tests/Fixtures/Fuzzing`). These fixtures are fuzzer mutations of the repository's own
test files, kept as test input only:

- **Text that XML cannot carry.** Control characters in legacy DOC, XLS and PPT document and custom properties,
  font names, slide text and XLS headers and footers reached the Open XML projection and failed the load. They now
  become U+FFFD, which keeps text offsets intact.
- **Legacy record arithmetic.** File offsets plus lengths in DOC character formatting, PPT notes and slide sizes,
  and XLS strings overflowed or read past the stream. They are now checked and rejected as invalid data, and the PPT
  slide size is kept inside the range Open XML allows.
- **Quadratic XLS column ranges.** Column records covering the whole sheet were expanded one column at a time and
  hung the load. Ranges are now merged as ranges.
- **XLS sheet names.** An empty or duplicated native sheet name projected under a new name broke the preservation
  snapshot and the active-tab selection. Such workbooks now load without native preservation, and the active tab is
  only set when the sheet exists under that name.
- **Other XLS values outside their range.** A NaN page margin, an extended colour index above 65535 and a picture
  anchored past the last column failed the projection. They are now ignored or clamped. A drawing record that
  declares a huge continuation length no longer reserves that memory before the data arrives.
- **PPT table borders.** A border wider than DrawingML allows failed the load; it is now clamped to 1584 points.
- **XLSX package metadata.** Non-numeric sheet ids, a sheet relationship to a missing part, a missing workbook part,
  short `_rels` part names and part names with XML-invalid characters raised framework exceptions. They are now
  skipped where the sheet can still be read, or rejected as invalid data. On .NET Framework, `ZipArchive` cannot open
  a package whose entry names contain a control character or one of `" < > |`, so such a package is rejected as a
  malformed package there.
- **Visio packages.** Package structure errors from `System.IO.Packaging` escaped as raw framework exceptions, a
  malformed hex colour threw, a master stored without a universal name could not be registered, and shapes with
  missing or duplicate IDs failed the page. Structure and shape ID errors are now `InvalidDataException`, a bad colour
  reads as black, and a master without a universal name falls back to its local name or ID.
- **PST stores.** A truncated header, offsets beyond the stream and a folder node listed twice raised framework
  exceptions while the store was opened. The first two are now rejected as invalid data, and the first copy of a
  duplicated folder wins.
- **MIME headers.** A header line whose name is only whitespace threw. It is now reported as a malformed header.
- **PDF.** In an encrypted file, a malformed hex string in the trailer raised `FormatException` while the file
  identifier was read, and a damaged TrueType glyph (contour ends out of order, data cut short) read past the font.
  The unreadable trailer now leaves the identifier to the cross-reference streams, and a damaged glyph has no outline.
- **RTF.** An unavailable ANSI code page threw, row controls inside nested table properties ended the outer row,
  and a list table that repeats a list id could not be written back (the reader writes HTML-encapsulated files while
  loading). The code page now falls back to Windows-1252, nested table properties no longer touch the outer table, and
  the last list with an id wins, as it already did for list lookups.
- **PPTX slides.** An empty slide part raised `InvalidOperationException`; it is now rejected as invalid data.
- **OneNote.** A root object reference larger than its limit raised a bare `IOException`; it is now a
  `OneNoteFormatException` like the reader's other format errors.

No defects were found in the archive and decoder targets, HTML, Markdown, EPUB or OpenDocument within these budgets.
One `xlsx` input that ran out of memory on the first pass is now rejected by the package loader's limits.

One `pdf-render` input took about 3 seconds to render its first page (9 seconds with coverage instrumentation on a
busy machine). That is slow rather than unbounded and is not treated as a defect here.

## Not covered yet

- The libFuzzer engine, the workflow and the OSS-Fuzz build have not been run end to end; the runs above used the
  local engine on macOS.
- Writers, converters and renderers other than PDF page 1 are reached only through what the load paths call.
- iWork, Access, Project, Jupyter, the CSV and data readers, vCard and iCalendar, TNEF on its own, images and fonts
  outside PDF have no targets yet.
