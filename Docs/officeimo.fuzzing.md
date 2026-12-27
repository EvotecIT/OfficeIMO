# Parser fuzzing

OfficeIMO reads files that usually come from someone else, so every reader that takes untrusted bytes has a fuzz
target. The harness lives in `Sources/OfficeIMO.Fuzzing`. It is a build-only console project: it is never packed,
never part of `dotnet test`, and fuzzing never runs on pull requests.

## Contract

Each target calls the public load path for one format and lets the reader do its normal work (page enumeration,
text extraction, rendering the first page, reading every archive member or mail item). Malformed input may be
rejected with:

- `OfficeInvalidFileException` for a damaged file or another format;
- `InvalidDataException` or `XmlException` from parsers below the load methods;
- `NotSupportedException` for a feature or variant the reader does not support;
- another exception type declared by OfficeIMO, such as the limit and password exceptions;
- `CryptographicException` when encrypted content is damaged or was changed.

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
| `pst` | `EmailStore.Open`, then the first 32 items; an item whose reference no longer resolves (`KeyNotFoundException` from `ReadItem`) is skipped, as mailbox migration and search do |
| `zimbra` | `EmailStore.Open` on generated Zimbra exports, then the first 32 items |
| `nsf` | `EmailStore.Open` on generated Notes databases with a repeating meeting, contacts and a group, then the first 32 items |
| `mbox` | `EmailMailbox.Load` |
| `dbx-olm` | `EmailStore.Open`, then the first 32 items |
| `msf` | `ThunderbirdSummary.Load` |
| `recurrence` | `IcsDocument.Load`, then `ExpandOccurrences` for one year |
| `bookmarks` | `BrowserBookmarks.Load` on HTML, JSON and property list files, then a save that has to read back the same |
| `zip`, `7z`, `rar`, `tar`, `cab-cpio-ar`, `iso-wim` | `ArchiveReader.Open`, then up to 64 members; `zip` and `rar` pass the password of the encrypted fixtures |
| `gzip`, `zstd`, `xz`, `bzip2`, `lz4` | `ArchiveCodec.Decompress` (`xz` also covers lzip) |
| `html`, `markdown` | `HtmlConversionDocument.Parse`, `MarkdownDocument.Parse` with HTML rendering |
| `epub`, `odf`, `onenote`, `visio` | `EpubDocument.Load`, `OdfDocument.Load`, `OneNoteSection.Load`, `VisioDocument.Load` |
| `jpeg`, `png-gif-bmp`, `tiff`, `webp`, `avif-heif`, `jpeg2000`, `jpeg-xr` | Image identification, metadata and decoding of every frame; `jpeg2000` also runs the decoder that PDF images use |
| `svg`, `metafile`, `font`, `jbig2` | `OfficeSvgDrawingReader`, EMF and WMF conversion to SVG, font loading with outlines, the JBIG2 decoder on the segments a PDF embeds |
| `visio-binary`, `xps`, `djvu`, `mobi`, `fb2` | `OfficeDocumentReader.ReadDocument` with every format registered |
| `xlsb`, `lotus-123`, `quattro-pro`, `works-sheet`, `sylk`, `dif`, `dbf` | The same reader on spreadsheets and tables |
| `wordperfect`, `old-word-processors` | The same reader on WordPerfect, Works, Write, Ami Pro, WordStar and Word Pro |
| `vcard`, `icalendar`, `tnef` | The same reader on contacts and calendars, `EmailDocument.Load` on `winmail.dat` |
| `address-book` | `OfflineAddressBook.Open` on version 4 details files, then entries, search, validation and the identity index |
| `emlx`, `mail-folder` | `EmailStore.Open` on Apple Mail messages with XML and binary metadata, and on Apple Mail, Maildir, Thunderbird and plain message folders |
| `mail-authentication`, `dkim-key` | `EmailDkim.VerifyAsync` and `EmailArc.VerifyAsync` on messages, and on DNS key records |
| `mail-pgp`, `mail-smime` | `EmailDocument.Security.Verify` and `Decrypt` with test keys and a certificate that exists only in memory |
| `mail-explain` | `EmailDocument.ExplainAsync` and `EmailReport.TryRead` on messages, delivery, read and abuse reports |
| `mail-salvage` | `EmailStore.Salvage` on DBX and OLM stores |
| `pst-recovery` | `EmailStore` validation, recoverable items, associated data, reminders, archive analysis and conversations on PST stores |
| `fast-transfer`, `outlook-values`, `store-settings` | `FastTransferMessage.Load`; recurrences, time zones, votes, user fields, address identifiers and compressed RTF; `EmailStoreConfigurationDictionary.Parse` |
| `mail-writers`, `mailbox-writers`, `calendar-contact-writers` | Mail, mbox, iCalendar and vCard files that are saved again; the copy has to say the same |
| `msi`, `rpm`, `deb`, `xar` | `ArchiveReader.ReadMsiPackageInfo` and `ReadLinuxPackageInfo`, then every member, for Linux and macOS packages also as the installed files |
| `compressed-tar`, `archive-stream`, `archive-volumes` | `ArchiveReader.Open` on compressed tar files, `Enumerate` on a stream that cannot seek, and RAR, ZIP, 7z and CAB sets of several volumes |
| `archive-recovery`, `archive-extract` | `ArchiveRecovery.Recover`, whose result has to be readable, and `ArchiveReader.Extract`, which must not write outside its folder |
| `lzma`, `brotli`, `unix-compress`, `zstd-dictionary` | `ArchiveCodec.Decompress`, and Zstandard with a dictionary from the input |
| `archive-writers`, `codec-writers` | `ArchiveWriter` and `ArchiveCodec.Compress` for every format and level; the content has to read back the same |
| `browser-profile`, `browser-backup` | `BrowserProfile` and `BrowserBackup` on Chromium, Firefox and Safari profiles: SQLite with its write-ahead log, JSON, mozLz4, preference and property list files |
| `convert-<format>` | Every file that can be read is converted to PDF, HTML, Markdown and images where the format has a route: Office formats, PDF, RTF, HTML, Markdown, OpenDocument, EPUB, EML, MSG, OneNote, Visio, Jupyter, AsciiDoc, LaTeX, XPS, DjVu, MOBI, FB2, MHTML and CHM |

`dotnet OfficeIMO.Fuzzing.dll list` prints the same list.

Readers that take several files (profiles, mail folders, archive volumes) get them as one ZIP, which the harness unpacks into
a temporary folder. Some formats protect their headers with checksums, so a changed file would always stop at the checksum.
For 7z, RAR, tar, xz, LZ4, UDF and address books the harness corrects the checksums of two in three inputs.

A conversion that fails while it writes its output raises `OfficeConversionException`, which holds the cause. A cause that
OfficeIMO raised on purpose, such as a font without the needed glyph or a line taller than the page, is a refusal. A
framework exception below it is a defect like any other.

## Running

`Build/Fuzzing/Invoke-Fuzzing.ps1` publishes the harness, instruments the OfficeIMO engine assemblies with
SharpFuzz (the harness does this itself through its `instrument` command), builds seed corpora and runs every
selected target for a time budget. Corpora, queues and findings go under `-OutputPath`, which must be outside the
repository.

```powershell
./Build/Fuzzing/Invoke-Fuzzing.ps1 -OutputPath ~/fuzz/officeimo -Seconds 600 -Parallel 4
./Build/Fuzzing/Invoke-Fuzzing.ps1 -OutputPath ~/fuzz/officeimo -Target pdf-load,pdf-render -Seconds 3600 -SkipBuild
```

The conversion targets run many engines on each input, which is 10 to 40 times slower with coverage instrumentation. Run
them on an uninstrumented build (skip the `instrument` command) and without network access, because a mutated document can
name any address.

Two engines are available:

- `Local` (default, any OS): an in-process coverage-guided fuzzer in the harness. It reads SharpFuzz coverage,
  mutates and splices inputs, and saves every input that raises a defect, with a `.txt` report. A hang or a process
  crash saves the running input and the target restarts for the rest of its budget. The managed heap is capped with
  `-MemoryLimitMB` (default 2048). The slowest input and the one that allocated most are kept beside the findings, so
  slow or memory-hungry files that stay under the limits can be looked at too.
- `LibFuzzer` (Linux): pass `-LibFuzzerDotnet` with a `libfuzzer-dotnet` binary built with
  `clang -fsanitize=fuzzer` from [libfuzzer-dotnet](https://github.com/Metalnem/libfuzzer-dotnet) at commit
  `bd39d4e88d715ab460a929943645be2a186cde52`.

Seeds come from the repository's own fixtures (matched by extension, smallest first) plus small generated inputs
for formats without fixtures (MSG, TNEF, PST, mbox, EPUB, EMF and WMF, HEIC grids, the old word processors, address books,
mail folders, S/MIME, installer and Linux packages, volume sets, browser profiles). Only files already in the repository are used, so no outside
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

The first 30 targets ran for 4 minutes each, then the formats with the most code behind them ran longer:

| Targets | Budget per target |
| --- | --- |
| the first 30 | 4 minutes |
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
- **Visio packages.** Package structure errors escaped as raw framework exceptions, a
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
  `OfficeInvalidFileException` like the reader's other format errors.

No defects were found in the archive and decoder targets, HTML, Markdown, EPUB or OpenDocument within these budgets.
One `xlsx` input that ran out of memory on the first pass is now rejected by the package loader's limits.

One `pdf-render` input took about 3 seconds to render its first page (9 seconds with coverage instrumentation on a
busy machine). That is slow rather than unbounded and is not treated as a defect here.

The image, font, metafile, old document and spreadsheet, e-book, contact and calendar targets ran for 2 minutes each,
together with crafted files that repeat or nest content on purpose. They found three defects:

- **Damaged XLSB workbooks.** A part that ends early raised `EndOfStreamException` when the file was read through
  `OfficeDocumentReader`. It is now an `OfficeInvalidFileException`, as in `ExcelDocument.Load`.
- **Composite glyphs.** A glyph whose component list is damaged drew nothing but was read again every time another glyph
  named it, which kept a 720 KB font busy for more than a minute. Every listed component now counts against the outline
  limit.
- **Metafile bitmaps.** Every record of an EMF or WMF could decode the same very large bitmap again. The bitmaps of one
  picture now share a limit of 400 million pixels, and a picture that passes it is reported as incomplete.

The conversion targets ran for 4 to 5 minutes each without coverage instrumentation. No input kept a conversion busy
without end. The defects were raw framework exceptions, grouped by cause:

- **Numbers a format cannot store.** Negative page sizes, tab stops and font sizes in RTF, huge CSS lengths, page margins
  larger than the page and very wide outlines failed the document that was being written. They are now ignored or limited.
- **Control characters.** RTF and HTML text could hold characters that no document format can store. They are dropped.
- **Names and links.** HTML element names, attribute names and language tags that XML does not allow failed the EPUB, and
  a link with a control character or an unusual host name failed the PDF.
- **Missing parts.** An unknown token, a missing embedded document or a part of the wrong kind in a DOCX or XLSX file
  raised `InvalidOperationException` or `ArgumentOutOfRangeException`; these are now `OfficeInvalidFileException`.
- **Notebook text.** JSON strings with invalid UTF-8, or with half of an escaped surrogate pair, failed only when a
  conversion read them. The first is now rejected while loading and the second reads as U+FFFD.
- **Structure.** An HTML list item outside a list and a LaTeX item with an unclosed argument failed the conversion.

The address book, Apple Mail, signature, encryption, report, salvage, package, volume, recovery, writer and browser targets
ran for 10 minutes each, and the older mail and archive targets again for 90 seconds to 3 minutes each. Hand-made files with deep nesting,
references to themselves, decompression bombs and huge declared sizes went through the new targets as well. No input hung,
used up memory or ended the process. The defects:

- **PST contents tables.** A table that names an item the store does not hold stopped the reminder list, the conversation
  graph and the exports with `KeyNotFoundException`, and an item listed twice stopped the conversation graph. The first is now
  reported like any other unreadable item, and an item appears once in the graph.
- **Outlook field definitions.** A field name with half of a surrogate pair raised `DecoderFallbackException`. The definitions
  now count as corrupt.
- **OpenPGP packets.** A packet with an unknown version raised an exception of the cryptography library. The message is now
  reported as malformed.
- **Dates before 1601.** Saving such a message as TNEF raised `ArgumentOutOfRangeException`. It now fails with the reason, as
  it did for MSG.
- **Damaged header names.** A header field such as `Sub ject` lost its invalid characters when the message was saved, and the
  copy then had a subject, or a sender, that the original did not show. Such a name now gets the prefix `X-`. Names with valid
  characters such as `_` and `.` are kept as they are.
- **SQLite logs.** A write-ahead log shorter than its header made a browser history fail as "kept changing". SQLite ignores
  such a log, and so does the reader now.

## Not covered yet

- The libFuzzer engine, the workflow and the OSS-Fuzz build have not been run end to end; the runs above used the
  local engine on macOS.
- Editing and saving a damaged document in its own format is reached only through conversions.
- The offline address book target reads the uncompressed version 4 details file. Compressed (LZX) downloads are refused, not read.
- Checksums inside SQLite logs and CAB data blocks are not corrected after a change, so most changes there end at the checksum.
- Calendars and contact cards accept the `\"` that older programs write inside a quoted parameter. A parameter that ends with a
  backslash can therefore be read in two ways when a quote and a colon follow in the value, so the target does not compare
  such files.
- Signature checks run without a certificate chain, revocation lists or key servers.
- iWork, Access, Project, Jupyter, and the CSV and data readers have no targets yet. HEIC images are read up to their
  layout; their HEVC data is decoded by the operating system, which the harness doesn't exercise.
