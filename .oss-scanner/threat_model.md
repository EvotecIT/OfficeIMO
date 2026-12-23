# OfficeIMO security audit

## Project and trust boundaries

OfficeIMO is an MIT-licensed .NET document toolkit. Its libraries read, create,
edit, convert, render and extract Word, Excel, PowerPoint, PDF, email,
archives, OneNote, Visio, OpenDocument, EPUB, markup and other structured
formats, without Microsoft Office installed. Applications use these libraries
in upload processing, document conversion and extraction pipelines, so assume
that input files and everything inside them are attacker controlled.

[SECURITY.md](../.github/SECURITY.md) describes the maintained boundaries. Treat
package parts, archive entries, metadata, embedded objects, relationships,
links, image and font data, markup and OfficeIMO.Tool MCP arguments as
untrusted. Filenames and URLs embedded in documents are data, not permission
to read local files, make network requests or execute content.

## Untrusted-input surfaces

| Surface | Public entry points | Packages |
| --- | --- | --- |
| Open XML packages (DOCX, XLSX, PPTX, macro-enabled and template variants) | `WordDocument.Load`, `ExcelDocument.Load`, `ExcelDocumentReader.Open`, `PowerPointDocument.Load` | OfficeIMO.Word, OfficeIMO.Excel, OfficeIMO.PowerPoint |
| Legacy compound files (DOC, XLS, PPT) | The same `Load` methods detect and import binary formats | OfficeIMO.Word, OfficeIMO.Excel, OfficeIMO.PowerPoint |
| PDF (object syntax, xref, filters, fonts, images, encryption, rendering) | `PdfDocument.Load`, `ExtractText`, `Render.Pages` | OfficeIMO.Pdf |
| RTF | `RtfDocument.Load`, `RtfDocument.Parse` | OfficeIMO.Rtf |
| Email (EML, MSG, TNEF, PST/OST, mbox, vCard, iCalendar) | `EmailDocument.Load`, `EmailStoreSession.Open`, `EmailMailbox.Load` | OfficeIMO.Email |
| Archives and compressed streams (ZIP, 7z, RAR 5 and 1.5-4.x, tar, CAB, XAR, cpio, ar, WIM, gzip, Zstandard, xz, lzip, bzip2, LZ4) | `ArchiveInspector.Open`, `GZipArchive.Decompress` and the other `*Archive.Decompress` methods | OfficeIMO.Archives |
| HTML and Markdown | `HtmlConversionDocument.Parse`, `MarkdownDocument.Parse` | OfficeIMO.Html, OfficeIMO.Markdown |
| EPUB, OpenDocument, OneNote, Visio | `EpubDocument.Load`, `OdfDocument.Load`, `OneNoteSection.Load`, `VisioDocument.Load` | OfficeIMO.Epub, OfficeIMO.OpenDocument, OfficeIMO.OneNote, OfficeIMO.Visio |
| OfficeIMO.Tool CLI and MCP server | Tool arguments, allowed filesystem roots | OfficeIMO.Tool |

## Priorities

- Parsers, decompressors, container readers and format detection: malformed
  lengths, offsets, dimensions, record chains, recursion, expansion and
  allocations. Check configured input, entry, nesting and output limits.
- Archive extraction and package relationships: traversal, rooted paths,
  filesystem escapes and unexpected external resource access.
- OfficeIMO.Security and document integration: encryption, password handling,
  integrity validation, signatures and inert treatment of active content. Use
  generated software keys and synthetic certificates for reproductions.
- Conversion, rendering and generated HTML: escaping and sanitization across
  trust boundaries, unsafe resource loading and active-content policies.
- OfficeIMO.Tool and workflow entry points: configured allowed filesystem
  roots, MCP argument validation and unintended file or process access.
- Email and compound-document readers: hostile attachments, nested containers,
  record references, decompression and caller-visible resource exhaustion.

All first-party source in this repository is in scope, including shared
components and host integration. The Linux image runs the managed engines.
The native Apple apps and Windows-only hosts can be read but not executed here.

## Environment and useful entry points

The checkout is `/src`. The Dockerfile installs the SDK named in `global.json`,
restores and builds `OfficeIMO.slnx` in Release, keeps the NuGet packages and
fixtures, and runs the security suite. Restore is an online setup step; during
an audit pass `--no-restore`. Test projects target `net10.0`.

Useful offline commands from `/src`:

```sh
dotnet test Sources/OfficeIMO.Security.Tests/OfficeIMO.Security.Tests.csproj -c Release -f net10.0 --no-build --no-restore --filter 'Category!=Performance'
dotnet test Sources/OfficeIMO.Reader.Tests/OfficeIMO.Reader.Tests.csproj -c Release -f net10.0 --no-build --no-restore --filter 'Category!=Performance'
dotnet test Sources/OfficeIMO.Tool.Tests/OfficeIMO.Tool.Tests.csproj -c Release -f net10.0 --no-build --no-restore --filter 'Category!=Performance'
```

Format suites such as `Sources/OfficeIMO.Pdf.Tests`, `Sources/OfficeIMO.Email.Tests`,
`Sources/OfficeIMO.Archives.Tests`, `Sources/OfficeIMO.Excel.Tests` and
`Sources/OfficeIMO.Word.Tests` provide more drivers and fixtures.

Parser fuzz targets are prebuilt under `/opt/officeimo-fuzz` (see
`Docs/officeimo.fuzzing.md`). Each target calls the public load path for one
format; exceptions outside the parser's contract are reported as defects:

```sh
dotnet /opt/officeimo-fuzz/bin/OfficeIMO.Fuzzing.dll list
dotnet /opt/officeimo-fuzz/bin/OfficeIMO.Fuzzing.dll repro pdf-load /path/to/input.pdf
dotnet /opt/officeimo-fuzz/bin/OfficeIMO.Fuzzing.dll run pdf-load --queue /tmp/q --findings /tmp/f --seeds /opt/officeimo-fuzz/seeds/pdf-load --seconds 600
printf '#!/bin/sh\nexec dotnet /opt/officeimo-fuzz/bin/OfficeIMO.Fuzzing.dll libfuzzer:pdf-load\n' > /tmp/pdf-load.sh
chmod +x /tmp/pdf-load.sh
libfuzzer-dotnet --target_path=/tmp/pdf-load.sh /tmp/q /opt/officeimo-fuzz/seeds/pdf-load
```

Some integration, browser, visual, cloud and independent-producer checks need
external tools or services this container does not supply. Unavailable
optional integrations are not vulnerabilities. Performance evidence is opt-in.

## Intended behavior and scope limits

- Malformed input is rejected with `InvalidDataException`, `XmlException` for
  malformed XML, `NotSupportedException` for an unsupported variant, or an
  exception type declared by OfficeIMO (corruption, format, limit, password and
  unsupported feature exceptions), or `CryptographicException` for an
  encrypted file opened without the right password. A loader may wrap one of
  these in an `IOException` that adds context. Other exception types from a parser, hangs,
  unbounded allocation and stack exhaustion are defects.
- Macro, VBA and script bytes are preserved as inert document data where
  supported. Preservation does not authorize execution. Do not execute embedded
  content.
- Check the actual public API and its configured limits. A caller explicitly
  opting into trusted raw markup or external resource access is a different
  boundary from an untrusted document bypassing a restrictive default.
- OfficeIMO.Reader.Web uses a caller-owned `HttpClient`. Its URI checks do not
  validate resolved addresses or redirects before connection; callers that
  accept untrusted URLs must enforce those network rules in their handler.
  Distinguish this documented contract from a bypass of an enforced policy.
- AngleSharp and Jint are the HTML parser and scripting providers. A flaw
  solely in an upstream dependency belongs to that dependency; report a
  first-party integration flaw when OfficeIMO's use or configuration creates it.
- Third-party comparison tools, benchmark baselines, fixtures and intentionally
  malformed test data are evidence, not separate audit targets.
- Do not contact production services, use real customer documents, access
  persistent signing stores or include secrets in a reproducer.

## Findings and severity

Include a minimal synthetic input, the affected public API and package, the
exact reproduction command, the observed impact and the trust boundary
crossed. Demonstrate the reachable production path, not only an isolated
internal helper.

Classify by demonstrated impact and realistic deployment. Unauthorized
execution, arbitrary file access or write, secret exposure, or an
authentication or integrity bypass may be high or critical. Resource
exhaustion from small untrusted input, or a bypass of configured bounds, is
meaningful; give the input size, limits, runtime and memory needed. A normal
parse rejection alone is not a vulnerability. Group reports that share a root
cause and list the affected sibling formats or entry points. A minimal patch
with a regression test is preferred.
