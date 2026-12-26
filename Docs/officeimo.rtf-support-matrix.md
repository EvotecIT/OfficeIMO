# OfficeIMO RTF support matrix

Last reviewed: 2026-09-30

Use this matrix to check whether an RTF workflow is fully modeled, broadly supported with a named fidelity boundary, preserved without semantic editing, or available only for extraction. The [machine-readable capability catalog](officeimo.rtf-capabilities.json) exposes the same classifications to tooling.

Status meanings:

- `Full`: the stated contract has a public API and focused evidence.
- `Broad`: useful coverage exists with a named fidelity boundary.
- `Preserved`: source syntax survives losslessly but is not fully semantic.
- `Extractive`: useful content and provenance are recovered without round-trip claims.

## Packages and conversion graph

```text
                        trusted round trip
                    HTML <--------------> RTF
                      ^                    |
                      |                    | semantic + result report
                 web-safe HTML             v
Reader chunks <------ RTF <-------------> Word/DOCX
                      |
                      +------> Markdown
                      |
                      +------> PDF (visual export)
                      ^
                      +------- PDF (extractive import)
```

| Area | Owner | Current contract |
| --- | --- | --- |
| Core syntax, semantic model, writer, limits, reports, and editing | `OfficeIMO.Rtf` | Reusable RTF engine. |
| Word mapping and document workflows | `OfficeIMO.Word.Rtf` | Thin bridge over `OfficeIMO.Word`. |
| Web-safe and round-trip HTML | `OfficeIMO.Html.Rtf` | URL/resource policy plus semantic HTML mapping over the independent HTML and RTF engines. |
| Markdown | `OfficeIMO.Rtf.Markdown` | Semantic `RtfDocument`/`MarkdownDocument` bridge. |
| PDF | `OfficeIMO.Rtf.Pdf` | Visual export and extractive import through `OfficeIMO.Pdf`. |
| Reader | `OfficeIMO.Reader.Rtf` | Bounded chunk, table, visual, warning, and provenance extraction. |

The packages target `netstandard2.0` and .NET 10; Windows builds also target .NET Framework 4.7.2.

## P0: safe and diagnosable ingestion

| Capability | Status | Contract and evidence |
| --- | --- | --- |
| <!-- capability:core-parse --> Core parsing | Full | `RtfDocument.Parse/Load` parse groups, controls, text, binary payloads, and recoverable malformed input. |
| <!-- capability:lossless-roundtrip --> Lossless round trip | Full | `RtfSaveOptions.PreserveSource` saves preserve source bytes, unknown destinations, binary payloads, and trailing bytes. Semantic writes are normalized. |
| <!-- capability:bounded-ingestion --> Bounded ingestion | Full | `RtfLoadOptions.UntrustedDefaults` caps input bytes/chars, depth, tokens, groups, text, binary, images, objects, and semantic blocks. |
| <!-- capability:cancellation --> Cancellation | Full | String, byte, file, and stream routes support cooperative cancellation through tokenization and semantic binding. |
| <!-- capability:unknown-diagnostics --> Unknown and preserve-only destinations | Full | Stable diagnostics identify unknown ignorable destinations and classified advanced families while the lossless path retains syntax. |
| <!-- capability:shared-report --> Shared conversion truth | Full | `RtfConversionReport` is used across semantic adapters. `ThrowIfLoss()` rejects flattened, omitted, blocked, or error diagnostics. `ToRtf()` reports normalization loss, including unbound syntax and stale encapsulated HTML. PDF uses `PdfConversionReport` with `RtfAction` details. |
| <!-- capability:web-safe-html --> HTML output profiles | Full | The default options block unsafe URL schemes, private metadata, and embedded images. `CreateRoundTripProfile()` is explicit trusted output. |

The untrusted profile is intentionally conservative. Applications can clone or create `RtfLoadOptions` with different limits, but uploaded RTF should not use the compatibility-oriented default without a host boundary.

## P1: interoperability and adapters

| Capability | Status | Contract and boundary |
| --- | --- | --- |
| <!-- capability:dbcs --> DBCS and font charset switching | Broad | Windows code pages 932, 936, 949, and 950 are decoded through `System.Text.Encoding.CodePages`; Word-style `fcharset` changes are honored. Composite-font parity is not claimed. |
| <!-- capability:outlook-html --> Outlook HTML encapsulation | Broad | `fromhtml`, `htmltag`, `htmlrtf`, and `mhtmltag` are recognized, modeled, written, and preferred by HTML conversion. Focused grammar tests are backed by a reproducible Outlook 16 in-memory MAPI `RTFBody` fixture with genuine `fromhtml` and `htmltag` controls. |
| <!-- capability:styles-numbering --> Styles and numbering | Broad | Effective paragraph and character formatting resolves inheritance, hidden text, explicit resets, and document defaults. Style-gallery hiding is separate from hidden text. Cycles and missing references resolve with bounded diagnostics; unsupported stylesheet syntax is reported as omitted. Semantic writing materializes supported effective body controls for native readers by default and reports the lost inheritance distinction; `MaterializeStyleFormatting = false` retains editable inheritance. Common list definitions, override starts, shared counters, and level restarts drive Word, HTML, Markdown, PDF, and Reader output. Modeled Word 6/95 `\pn` controls and marker formatting survive semantic writes. The Word bridge retains editable single-level legacy bullets and decimal lists; unsupported legacy controls or mismatched marker caches retain text with `RtfWordLegacyNumberingFlattened`. Embossed and engraved text in PDF, effective table styles, unsupported number formats, themes, and latent styles remain gaps. |
| <!-- capability:nested-tables --> Nested tables | Broad | Native core, HTML, Word, and PDF nesting is supported. PDF flattens and reports nested tables in rows with a vertically merged cell, in tables inside columns, in cells too narrow for text, and under a caller's table style that sets fixed row heights, shrunk text, a caption or a position. Markdown and Reader flatten nested tables and report that action. |
| <!-- capability:images --> Images | Broad | PNG, JPEG, and supported DIB data use the shared drawing layer. Picture scale and crop geometry map through Word, HTML, and PDF, with validation and fallback diagnostics. Markdown has a media callback; PDF draws WMF and EMF pictures as vectors, or uses the image converter callback when one is set. |
| <!-- capability:notes-markdown --> Markdown notes and media | Broad | Footnotes/endnotes become Markdown references and definitions. Headers/footers remain explicit diagnostic omissions. |
| <!-- capability:advanced-destinations --> Advanced RTF families | Preserved | Move revisions, protection exceptions, index/TOC entries, custom XML, smart tags, and related destinations are classified and diagnosed. Not every family is semantically editable. |
| <!-- capability:word-workflows --> Word workflows | Broad | Result-bearing mail merge, cross-run find/replace, field update, append/merge, and comparison route through `OfficeIMO.Word` and return combined conversion/workflow reports. |
| <!-- capability:pdf-adapter --> PDF bridge | Broad | Export maps semantic layout, tables, images, links, notes, section-owned running stories, and section columns of equal or different widths in either direction. Page-starting section geometry, page-number continuation/restarts, and parity padding are supported. Column-starting section transitions and continuous-section page-setting changes produce flattening diagnostics. Import is logical extraction, not lossless PDF reconstruction. |
| <!-- capability:reader-adapter --> Reader bridge | Extractive | Emits bounded chunks, Markdown-friendly tables, image placeholders, source metadata, and parser/conversion warnings. |
| <!-- capability:producer-corpus --> Producer corpus | Broad | Interoperability coverage includes real Word 16, reproducible Outlook 16 Save As and MAPI HTML-encapsulation files, a pinned external WordPad/RichEdit artifact, four LibreOffice regressions, external Google Docs, macOS TextEdit/RTFD, Epic EHI, CRM-workflow, and helpdesk-workflow artifacts, and a reproducibly generated GemBox.Document fixture. CRM and helpdesk files are workflow evidence, not vendor-native exports. |

Each producer entry identifies whether its bytes are redistributed, verified externally, generated reproducibly, or synthetic. This prevents a grammar sample from being mistaken for producer interoperability. The [producer manifest](../Sources/OfficeIMO.Rtf.Tests/Documents/RtfCorpus/corpus-manifest.json) records exact provenance; `Build/Test-RtfExternalProducerEvidence.ps1` reproduces bounded read, web-safe HTML, Markdown, and diagnostic-preserving Word conversion for external samples.

## P2: editing and scale

| Capability | Status | Contract and boundary |
| --- | --- | --- |
| <!-- capability:semantic-editing --> Semantic editing | Full | Clone; block insert/remove/move; paragraph/table/image insertion; cross-run text replacement; and cross-paragraph bookmark replacement are native `RtfDocument` operations. |
| <!-- capability:lossless-structural-editing --> Lossless structural editing | Broad | Root syntax fragments/nodes can be inserted, removed, or moved; pictures and destination-group content such as headers/footers can be replaced without normalizing unrelated syntax. |
| <!-- capability:document-merge --> Semantic document merge | Broad | `AppendDocument` clones and remaps fonts, colors, revision authors, styles, list definitions/overrides, blocks, tables, and notes. List discovery includes notes, field/object content, and text boxes. An empty destination adopts unset global settings; composites retain destination settings and report differences. Stale aggregate counts are cleared, and alternate HTML omission is reported. `PreserveSections = true` retains source sections, page defaults, and running stories; the default reports discarded document/section layout and stories. Conflicting document metadata and unsupported resources produce diagnostics. |
| <!-- capability:fuzz-properties --> Seeded fuzz/property lane | Full | Valid exact round trip, malformed groups, extreme control parameters, Unicode fallback widths, binary lengths/limits, and semantic normalization run on all RTF test targets. |
| <!-- capability:benchmark-budgets --> Performance and allocation budgets | Full | BenchmarkDotNet covers scale comparison; isolated probes enforce elapsed, allocation, peak-working-set, output-size, and corpus-size ceilings for core plus every adapter. The enforced operations include untrusted parsing, web-safe HTML, and a real producer-scale GemBox fixture in addition to synthetic small, medium, and large documents. |
| <!-- capability:conversion-docs --> Living documentation | Full | This matrix, the capability manifest, package READMEs, safe/strict recipes, workflow examples, and benchmark commands are checked into the owning repository. |

## Adapter fidelity summary

| Feature | Word | HTML | Markdown | PDF export | Reader |
| --- | --- | --- | --- | --- | --- |
| Paragraphs and rich runs | Broad | Broad | Broad | Broad | Extractive |
| Links and bookmarks | Broad | Broad with URL policy | Broad | Broad | Extractive |
| Styles and lists | Broad | Broad | Broad | Partial visual mapping | Extractive |
| Tables and merged cells | Broad | Broad | Broad | Broad | Extractive |
| Nested tables | Broad | Broad | Flattened + diagnostic | Broad | Flattened + diagnostic |
| Images | Broad | Resolver or trusted data URI | Export callback | PNG/JPEG/DIB/WMF/EMF | Visual placeholder |
| Notes | Broad | Broad | Markdown footnotes | Appended semantic notes | Extractive |
| Headers/footers | Broad | Round-trip profile; otherwise omitted + diagnostic | Omitted + diagnostic | Broad text mapping | Extractive |
| Equations | Text on one line | Text on one line | Text on one line | Text on one line | Text on one line |
| Section layout | Broad | Metadata plus CSS subset | Flattened + diagnostic | Page-starting geometry and columns; named limits | Extractive |
| Objects/shapes | Shapes with text as text boxes, or lines of text in notes, comments and nested text boxes, + report; others omitted + report | Metadata/text subset | Text + diagnostic | Text/image subset + report | Text/placeholder subset |

## Character, table-style and list formatting

RTF has no table styles or document defaults that other readers apply reliably, so Word-to-RTF writes their effect: defaults go into the styles based on nothing, and cell shading, borders, alignment and character formatting from a table style go onto the cells, paragraphs and runs they reach. RTF readers therefore show the same table, but the table no longer follows its Word style.

List markers keep their font, size, colour, emphasis and number format through `RtfListLevel.MarkerFormat` in RTF, Word, HTML and PDF. Bullets coded for Symbol or Wingdings appear as the matching Unicode character in HTML and PDF. Picture bullets keep their picture through `RtfListLevel.Picture` in all four.

PDF export draws capitals, small capitals, character spacing, scaling, raised or lowered text, outlined and shadowed text, and borders around characters. Neighbouring runs with the same border share one box. Emboss and imprint effects are not drawn and are reported.

## Paragraph layout boundaries

The core retains the signed `\sl` value and `\slmult` mode. Word conversion and direct PDF export distinguish positive minimum heights, negative exact advances, and multiples in 240ths of a line. Parsed paragraphs use their active stream spacing and tab-stop state, including implicit single spacing; a style reference does not reintroduce inactive spacing or tab stops. API-authored paragraphs inherit omitted spacing and an empty direct tab-stop list from their paragraph style. Resolving formatting leaves the source model unchanged. After source-style resolution, parsed non-auto before/after gaps default to zero; Word conversion writes those zeros explicitly rather than inheriting destination paragraph gaps.

The Word bridge applies its common paragraph-formatting path to body paragraphs, table cells, notes, and running stories. Direct PDF export retains supported alignment, indentation, paragraph gaps, line spacing, and tabs separately for body, cell, and appended note paragraphs. Its notes remain appended semantic content with one label per note, rather than native page-footnote placement or endnote continuation. Broader native pagination and typography remain outside this profile.

RTF tab lists replace inherited lists. The Word bridge clears unused tab positions from the associated style chain so retaining a Word style cannot reintroduce those stops. In the other direction, a paragraph that clears an inherited tab stop gets its complete resolved tab list. Paragraph frames, drop caps included, keep their size, position, wrapping and distance to the text in both directions, and PDF export places them on the page.

For non-exact PDF line spacing, selected font programs and resolved run sizes supply usable line metrics where available; otherwise, the shared PDF spacing policy remains in effect. Font substitution can change line heights and page breaks. Exact spacing retains its requested advance.

Direct RTF PDF export disables pair kerning for runs without a positive source threshold. A positive `Kerning` threshold is compared with the effective font size, including inherited formatting or the PDF default; kerning applies at or above that size threshold.

Direct RTF PDF export defaults to preserving source spaces unless the caller explicitly selects a whitespace mode. Default table imports preserve a borderless, zero-padding source instead of adding Word/PDF convenience styling; explicit source cell borders and padding retain their supported mapping.

The Word bridge maps an explicit half-gap shared by every row to direct table cell margins for values from 0 through 32,767 twips. Under modern Word layout, the stored table indent equals the uniform source row indent. Legacy Word layout includes the half-gap when the sum fits the Word integer range; reverse conversion uses the source document's compatibility mode to recover the row indent. Symmetric direct margins in twips supply the recovered half-gap; other direct margins remain row padding. The borderless left-aligned zero/300-twip fixture profile retains the native-imported content origin across the two layout modes. Word ignores table indentation for centered and right-aligned tables, whose placement follows the selected Word layout mode. Direct PDF export uses nonnegative row half-gaps as fallback horizontal padding unless a caller table style is selected. Explicit cell padding overrides row padding and the gap. These contracts do not establish native layout for arbitrary padding, borders or alignments.

Word-to-RTF retains supported mixed-run text, tabs, breaks, images and every note reference in source order. The common Word online-table normalizer preserves explicit nested host-cell margins and direct top-border declarations, including zero margins and border suppression.

The raw `Settings.NoteMode` retains a declared `\fet` value separately from note kind and placement. Parsed absent/legacy mode projects ordinary notes with absent or section-end placement to section-end Word endnotes. Fresh API-authored documents default to mixed-note mode and semantic writing records it even for note-free documents; modern ordinary notes and explicit `\ftnalt` endnotes retain their separate kinds. Semantic normalization retains an explicitly empty final footnote or endnote paragraph and its paragraph formatting without adding another paragraph. Direct PDF notes remain appended semantic content.

| Conversion | Unsupported layout and fallback |
| --- | --- |
| RTF to PDF | Paragraph frames in table cells, notes and columns, or with a page or column break inside, become ordinary flow with `ParagraphFrameFlattened`. Borders and shading that differ between the paragraphs of one frame, and lines between them, are omitted with `FrameDecorationsOmitted`. |
| Word to RTF | A frame set in the document defaults becomes ordinary flow with `WordRtfParagraphFramesFlattened`. Frames of paragraphs and styles are kept. |
| Word to RTF | Picture bullets without a picture, or with one in a format RTF does not store, become their text character with `WordRtfPictureBulletsFlattened`. |
| RTF to PDF | Borders and shading of paragraphs in rows with a vertically merged cell, in tables inside columns, in cells too narrow for text, and under a caller's table style that sets fixed row heights, shrunk text, a caption or a position, are omitted with `CellParagraphDecorationsOmitted`. |
| RTF to Word and PDF | The position of floating tables is not carried over, so they stay in ordinary flow. |
| Word to RTF | Tab stops to the left of the paragraph margin are omitted with `WordRtfNegativeTabsOmitted`. |
| RTF to Word | Page sizes, margins, line numbering, note numbers and default tabs outside the range Word stores are ignored, so Word's defaults apply. |
| RTF to Word | Missing, mixed, negative or unrepresentable row half-gaps use zero table margins with `RtfWordTableCellGapFlattened`; explicit row/cell padding still applies. |
| Word to RTF | Nonzero spacing between separated cells is omitted with `WordRtfTableCellSpacingOmitted`; it is not an RTF half-gap. |

These diagnostics describe conversion losses. Strict callers can reject them with `ThrowIfLoss()`. When composing a Word bridge with PDF conversion, carry the bridge report with `WithSourceConversionReport(...)` so saving the PDF retains those source losses.

## Safe and strict recipe

```csharp
RtfLoadOptions limits = RtfLoadOptions.UntrustedDefaults;
using FileStream input = File.OpenRead("upload.rtf");
RtfDocument read = await RtfDocument.LoadAsync(input, limits, cancellationToken: cancellationToken);

var htmlOptions = new RtfHtmlExportOptions();
OfficeConversionReport conversion = null!;
htmlOptions.OnReport = r => conversion = r;
string html = read.ToHtml(htmlOptions);

var report = new RtfConversionReport();
report.AddReadDiagnostics(read.Diagnostics, "upload.rtf");
report.ThrowIfLoss();
conversion.ThrowIfLoss();
```

Use strict mode when the workflow must reject any degradation. For display or extraction workflows, inspect `Diagnostics` and decide which explicit flatten/omit/block actions are acceptable.

## Performance commands

```powershell
# Validate every benchmark case without collecting publication measurements.
dotnet run -c Release --framework net10.0 --project .\OfficeIMO.Rtf.Benchmarks\OfficeIMO.Rtf.Benchmarks.csproj -- --filter "*" --job Dry --noOverwrite

# Enforce the committed small/medium/large regression ceilings.
dotnet run -c Release --framework net10.0 --project .\OfficeIMO.Rtf.Benchmarks\OfficeIMO.Rtf.Benchmarks.csproj -- --verify-budgets --json .\artifacts\rtf-budget-report.json

# Recheck the external producer records without redistributing their source bytes.
pwsh .\Build\Test-RtfExternalProducerEvidence.ps1

# Collect focused BenchmarkDotNet measurements.
dotnet run -c Release --framework net10.0 --project .\OfficeIMO.Rtf.Benchmarks\OfficeIMO.Rtf.Benchmarks.csproj -- --filter "*RtfCoreBenchmarks*" --job Short --noOverwrite
```

Budget ceilings are regression safeguards, not competitor claims. Use the same runtime, corpus, and hardware when comparing historical results.
