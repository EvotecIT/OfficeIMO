# Export and conversion options in 4.0

OfficeIMO 4.0 is the one breaking release. Before it, each package designed its
export options on its own, so the same idea had several names, and some options
did nothing, did different things on different overloads, or duplicated another
option. A fragment is `Fragment`, `FragmentOnly`, `Kind = Fragment` or
`EmitDocumentShell = false` depending on the converter; a size limit starts with
`Max` in one package and `Maximum` in the next; Word to PDF forgets `FailOnLoss`
on four of its six overloads. This document fixes one name per concept, says
which concepts live in shared option groups, lists the renames, and lists the
cleanup that goes with them.

The rules apply to every public `…Options` type that controls an export,
conversion, render, save or write, and to the PSWriteOffice `New-Office*Options`
cmdlets that build them. They also apply to any options type added later.

## How the inventory was taken

A script walked `Sources/` (packages only: tests, benchmarks, verification and
AOT smoke projects excluded) and collected every public class or record whose
name ends in `Options`, with its public properties and defaults. That found 683
options types; 312 of them control an export, conversion, render, save or write.
A second pass grouped the properties of those types by concept. Inherited
properties come through the base types, which were inspected by hand.

What the inventory showed:

- `OfficeHtmlDocumentOptions` (property `DocumentOutput`: shell, title,
  language, theme, default styles, body class, newline) is shared by five HTML
  exporters only: Excel, PowerPoint, Word, PDF and RTF to HTML. Each of them
  also re-exposes the group's members as flat "compatibility alias" properties
  (23 members), and Excel, PowerPoint and Word keep a `Profile` bridge to an older
  enum.
- Markdown, OneNote (two exporters), Jupyter, PDF logical tables and CHM build
  HTML with their own shell switches (`Kind`, `Fragment`, `EmitHtmlDocumentShell`,
  `HtmlDocumentTitle`, `DocumentTitle`). `OfficeIMO.Markdown` cannot use the
  shared group today because the group lives in `OfficeIMO.Html`.
- Limits use `Max` 1,119 times and `Maximum` 202 times, plus `…Count` and
  `…Chars` suffixes on some of them.
- Loss handling has five shapes: `FailOnLoss` (77 types, default off),
  `AllowLoss` (9 save options, default blocks), and the `LossPolicy` enums of
  OpenDocument and Email, plus `FidelityPolicy` on the HTML renderer.
- Image handling has seven enums or booleans for "embed, write files or leave a
  placeholder".
- Ten options types carry a `CancellationToken`; everywhere else the token is a
  method parameter.

## Vocabulary

One name per concept. "Group" means the member lives in a shared options group
rather than on each format's options.

| Concept | Name and type | Where | Replaces |
| --- | --- | --- | --- |
| Full document or fragment | `EmitDocumentShell` (bool) | HTML group | `Fragment`, `FragmentOnly`, `Kind`, `EmitHtmlDocumentShell`, `IncludeCssInFragment` |
| Document title (metadata: `<title>`, PDF Info, file name) | `Title` (string?) | HTML group; flat on other outputs | `DocumentTitle`, `HtmlDocumentTitle`, `DocumentTitleFallback` |
| Generated document heading (visible `h1` or title shape) | `IncludeHeading` (bool) | per format | `IncludeTitle` (OneNote page render, Visio visual, Markdown TOC) |
| Generated per-part headings | `Include<Part>Headings` (bool): `IncludeSheetHeadings`, `IncludeSlideHeadings`, `IncludeChapterHeadings` | per format | `IncludeChapterTitle`, `IncludeSourceTitles` |
| Source metadata carried into the output | `IncludeMetadata` (bool) | per format | unchanged; one meaning: copy source properties where the target has a place for them |
| Built-in stylesheet | `IncludeDefaultStyles` (bool) | HTML group | `IncludeDefaultCss`, `CssDelivery.None`, `ApplyDefaultTheme` (where it means the built-in CSS) |
| Stylesheet preset | `Style` (enum) | HTML group; `MarkdownHtmlStyle` for Markdown | `Theme` of type `OfficeVisualThemeKind` |
| Palette and typography | `Theme` (`OfficeTheme?`) | HTML group; flat elsewhere | `DocumentTheme` |
| Body CSS class | `BodyClass` (string) | HTML group | Markdown's own `BodyClass` |
| Output language (BCP 47) | `Language` (string?) | HTML group; `PdfCreateOptions.Language` | unchanged |
| Value formatting culture | `Culture` (`CultureInfo`) | per format | `FormattingCulture` |
| Line ending | `NewLine` (string: LF, CRLF or CR) | HTML group; flat on text writers | `LineEnding`, `OutputLineEnding` |
| Text encoding | `Encoding` | per format | unchanged |
| Whether images are written at all | `IncludeImages` (bool) | per format | `IncludePictures`, `IncludeMedia`, `ImportImages`, `ImportPictures` |
| How images are written | `ImageExportMode` (`OfficeImageExportMode`: `Embedded`, `Files`, `Placeholder`, `None`) | per format, shared enum in Core | `EmbedImages`, `EmbedImagesAsBase64`, `EmbedImagesAsDataUri`, `Base64Images`, `PdfHtmlImageExportMode`, `PdfLogicalMarkdownImageExportMode`, `WordMarkdownImageExportMode`, `MarkdownHtmlBase64ImageHandling` |
| Folder for written images | `ImageDirectory` (string?) | per format | `Base64ImageOutputDirectory` |
| Default body font | `FontFamily` (string?) | per format | `DefaultFontFamily`, `DefaultFont`, `DefaultFontName` |
| Font sources | `Fonts` (`OfficeFontFaceCollection`) | per format | Visio `FontFilePath`, `FontFaceName`, `FontCollectionIndex` |
| Limits | `Max<Plural noun>[Per<Scope>]`, `MaxTotal…` for sums; units `Bytes`, `Characters`, `Pixels` | per format | `Maximum…`, `…Count`, `…Chars` |
| Row, column and cell limits | `MaxRows`, `MaxColumns`, `MaxCells`, with `PerSheet`, `PerSlide`, `PerPage`; `MaxTableRows`, `MaxTableColumns`, `MaxTableCells` for tables inside documents | per format | `MaximumRows`, `MaximumColumns`, `MaximumExpandedCells`, `MaximumRenderedCells`, `MaxConvertedTableCells` |
| Lower bounds | `Min…` | per format | `Minimum…` |
| Loss | `FailOnLoss` (bool) | per format | `AllowLoss`, `LossPolicy`, `ConversionLossPolicy`, `HtmlRenderOptions.FidelityPolicy` |
| Diagnostics returned while converting | the result or report object; `DiagnosticSink` only where the method returns no report | per format | `OnWarning` |
| Diagnostics printed into the output | `Include<Kind>Diagnostics` (bool) | per format | unchanged |
| Diagnostic cap | `MaxDiagnostics` | per format | `MaximumDiagnostics` |
| Cancellation | method parameter `CancellationToken cancellationToken`, never an options property | methods | the `CancellationToken` property on 10 options types |
| Progress | `Progress` (`IProgress<T>?`) on the options | per format | unchanged |
| Output of a sub-step | one property per sub-step, typed by that step's options (`PdfOptions` is always `PdfCreateOptions`) | per format | `PdfOptions` holding a converter's options in the ODT, ODS and CHM PDF wrappers |

### Rules behind the names

- **`Title` is metadata, `IncludeHeading` is chrome.** Setting `Title` never
  adds or removes visible content. `IncludeHeading` controls the generated
  heading; its text is `Title`, or the source's own title, or the format's
  fallback. `Title = null` means "use the source's title".
- **Per-part headings name the part.** The part noun is format-specific (sheet,
  slide, chapter, page), so the switch is `Include<Part>Headings` on that
  format's options, not a shared `IncludePartHeadings`.
- **Group what every output of a kind shares, nothing more.** HTML exporters
  share the HTML document group because they all write the same `<html>` shell.
  Generated headings stay per format because only some exporters generate one.
  PDF exporters already share `PdfCreateOptions` through `PdfOptions` and use
  identical flat `FontFamily`, `ResourcePolicy` and `TextFallbacks`; no new PDF
  group is needed.
- **No flat aliases of group members.** An exporter that composes a group
  exposes it once (`DocumentOutput`) and never mirrors its members.
- **Composition is fine, wrapping is not.** An options type may hold the
  options of the steps it runs (OneNote to HTML holds its Markdown projection
  and Markdown-to-HTML options). It never copies a sub-step's members onto
  itself, and never adds a switch that overrides one (`OneNoteHtmlExportOptions.Fragment`).
- **Booleans read positively.** `IncludeX`, `EmitX`, `FailOnLoss`. Negation is a
  PowerShell switch concern only (below).
- **Limits are nullable only where "no limit" is a real choice.** A limit
  property's default is a documented constant named `DefaultMax…`.

## Shared groups

| Group | Members | Lives in | Used by |
| --- | --- | --- | --- |
| `OfficeHtmlDocumentOptions` (property `DocumentOutput`) | `EmitDocumentShell`, `Title`, `Language`, `Style`, `Theme`, `IncludeDefaultStyles`, `BodyClass`, `NewLine` | moves from `OfficeIMO.Html` to `OfficeIMO.Core` so Markdown and Jupyter can use it | Excel, PowerPoint, Word, PDF, RTF, Markdown, OneNote visual, Jupyter, PDF logical tables to HTML; Markdown-backed exporters (OneNote, Jupyter, CHM) through their Markdown-to-HTML options |
| `PdfCreateOptions` (property `PdfOptions`) | PDF writer settings, including `Language` and `Theme` | `OfficeIMO.Pdf` (unchanged) | every exporter that writes PDF |
| `OfficeImageExportOptions` (base type) | raster and SVG output: format, scale, limits, `Fonts`, `Progress` | `OfficeIMO.Core` (unchanged) | Excel, PowerPoint, Word, Visio, OneNote, PDF page images, HTML rendering |
| `OfficeImageExportMode` (enum) | `Embedded`, `Files`, `Placeholder`, `None` | new in `OfficeIMO.Core` | every exporter that can embed or link images |

`OfficeVisualThemeKind` becomes `OfficeHtmlStyle` (values unchanged: `Plain`,
`WordLike`, `TechnicalDocument`, `GitHubLike`, `Compact`, `Report`), since it
chooses a stylesheet rather than a theme.

## Defaults that differ, and why

| Option | Differs where | Why |
| --- | --- | --- |
| `EmitDocumentShell` | `false` for Markdown to HTML, `true` elsewhere | Markdown HTML is mostly embedded in a host page or a chat renderer; office documents convert to standalone pages. Each keeps today's output. |
| `IncludeDefaultStyles` | `false` for Excel HTML unless a named profile is used, `true` elsewhere | Excel semantic tables are meant to be styled by the host. Unchanged. |
| `IncludeSheetHeadings` | `true` for Excel to HTML (new), `false` for Excel to PDF | HTML always wrote an `h2` per sheet, which also gives each sheet section an accessible name; PDF follows Excel's print layout, which has no sheet headings. Both keep today's output. |
| `FailOnLoss` | `true` on save options (native and legacy formats), `false` on exports | A save that drops content from a document the caller opened is a surprise and is blocked today (`AllowLoss = false`); a conversion to another format reports its loss and lets the caller decide. |
| `NewLine` | CRLF for CSV, LF elsewhere | RFC 4180. |
| Limits | per format | Sized to each format's realistic workloads; the name is shared, the value is not. |

## Renames by package

Counts are member renames, moves and removals in public options types.
"Limits" are the mechanical `Maximum`/`Minimum`/`Count`/`Chars` renames
(279 in 40 packages, no collisions with existing members); "other" are the
renames listed after the table.

| Package | Limits | Other | Notes |
| --- | ---: | ---: | --- |
| OfficeIMO.Core | 58 | 6 | receives `OfficeHtmlDocumentOptions` and `OfficeImageExportMode`; `OfficeVisualThemeKind` → `OfficeHtmlStyle`; 3 cancellation tokens move to parameters |
| OfficeIMO.Pdf | 40 | 3 | PDF logical table and Markdown HTML/image switches |
| OfficeIMO.Workflows | 26 | 0 | |
| OfficeIMO.PowerPoint | 19 | 2 | `AllowLoss`, animation inspection token |
| OfficeIMO.Email | 15 | 4 | loss policies |
| OfficeIMO.Visio | 14 | 4 | font fields fold into `Fonts`; PNG save token |
| OfficeIMO.Excel | 13 | 4 | `AllowLoss`; three tokens |
| OfficeIMO.Html | 12 | 4 | group moves out; `FidelityPolicy`, `DefaultFontFamily`, `MaxPageCount` |
| OfficeIMO (converter) | 8 | 0 | |
| OfficeIMO.Reader.Core | 8 | 0 | |
| OfficeIMO.ChartForgeX | 7 | 1 | `IncludeTitle` → `IncludeHeading` |
| OfficeIMO.OpenDocument | 7 | 1 | `OdfConversionLossPolicy` removed |
| OfficeIMO.Word.Html | 0 | 10 | 6 aliases, `Profile`, `EmbedImagesAsBase64`, `UseSharedDocumentShell` |
| OfficeIMO.Excel.Html | 0 | 9 | 6 aliases, `Profile`; adds `IncludeHeading`, `IncludeSheetHeadings` |
| OfficeIMO.PowerPoint.Html | 0 | 7 | 6 aliases, `Profile` |
| OfficeIMO.Html.Pdf | 2 | 7 | 5 aliases, `ImageExportMode`, `DocumentTitleFallback` |
| OfficeIMO.Html.Rtf | 0 | 7 | 6 aliases (incl. `FragmentOnly`), `EmbedImagesAsDataUri` |
| OfficeIMO.Markdown | 0 | 9 | Markdown-to-HTML composes the group (`Kind`, `Title`, `BodyClass`, `IncludeCssInFragment`, `CssDelivery.None`, `ApplyDefaultTheme`), TOC `IncludeTitle`, `OutputLineEnding`, `AllowLoss` |
| OfficeIMO.OneNote / .Html / .Markdown | 1 | 8 | `IncludeTitle`, `DefaultFont`, `Fragment`, `DocumentTitle`, flat shell members, `EmbedImages` (2) |
| OfficeIMO.Jupyter / .Html | 0 | 2 | `Fragment`; `AllowLoss` |
| OfficeIMO.Word.Markdown / Markdown.Html | 2 | 4 | `ImageExportMode`, `OnWarning` (2), `Base64Images` + directory |
| OfficeIMO.Excel/PowerPoint/Word.OpenDocument, Odg.Pdf | 5 | 4 | `LossPolicy` → `FailOnLoss` |
| OfficeIMO.Odt.Pdf, Ods.Pdf, Chm.Pdf | 0 | 3 | `PdfOptions` holding a converter's options → `WordPdfOptions`, `ExcelPdfOptions`, `HtmlPdfOptions` |
| OfficeIMO.Chm | 0 | 1 | `EmbedImages` |
| OfficeIMO.Epub.Image | 0 | 1 | `IncludeChapterTitle` → `IncludeChapterHeadings` |
| OfficeIMO.Pdf.PowerPoint | 1 | 1 | `IncludeSourceTitles` → `IncludeSlideHeadings` |
| OfficeIMO.AsciiDoc, Latex, Bibliography, Yaml | 6 | 6 | `LineEnding` → `NewLine` |
| OfficeIMO.Rtf | 1 | 1 | `DefaultFontName` → `FontFamily` |
| OfficeIMO.Invoicing.Pdf | 0 | 1 | `FormattingCulture` → `Culture` |
| Access, Project, Publisher save options | 0 | 3 | `AllowLoss` → `FailOnLoss` |
| OfficeIMO.Adf | 1 | 1 | token |
| Remaining 13 packages | 15 | 0 | limits only |

Total: 279 limit renames and about 125 other changes, 23 of them alias removals.

### Excel to HTML (the trigger)

`ExcelHtmlExportOptions` gains:

- `IncludeHeading` (default `true`): the `<h1>` with `DocumentOutput.Title`, the
  workbook's title property, or "Excel Workbook".
- `IncludeSheetHeadings` (default `true`): the `<h2>` with the sheet name at the
  start of each sheet section. With it off, the section keeps its
  `data-officeimo-sheet` attribute and gets an `aria-label` with the sheet name,
  so it stays navigable.

Both apply to the semantic and visual-review profiles. Output with the defaults
is unchanged. `New-OfficeExcelHtmlOptions` gets `-NoHeading` and
`-NoSheetHeadings`.

## PowerShell

Cmdlet parameters use the option's name. A `[switch]` turns on an option whose
default is off. An option that defaults to on gets a negated switch:

| Option (default on) | Switch |
| --- | --- |
| `IncludeX` | `-NoX` (`-NoHeading`, `-NoSheetHeadings`, `-NoSlideHeadings`, `-NoMetadata`, `-NoImages`) |
| `IncludeDefaultStyles` | `-NoDefaultStyles` |
| `EmitDocumentShell` | `-NoDocumentShell` |
| `FailOnLoss` on save options | `-AllowLoss` (kept; it reads better than a double negative) |

Changes in the 68 `New-Office*Options` cmdlets:

- 128 limit parameters follow the limit rule (97 `Maximum…`, 3 `Minimum…`,
  28 `…Count`/`…Chars`).
- `-IncludeDefaultCss` (RTF and Word HTML) → `-NoDefaultStyles`; `-Fragment`
  (PDF HTML) → `-NoDocumentShell`; `-LineEnding` → `-NewLine`; `-LossPolicy`
  (three OpenDocument cmdlets) → `-FailOnLoss`; `-MaxEmbeddedImageSize` →
  `-MaxEmbeddedImageBytes`; `-Font` (11 cmdlets) → `-FontFamily`; `-Theme` on
  the Excel and PowerPoint HTML cmdlets → `-Style`.
- Excel HTML: new `-NoHeading` and `-NoSheetHeadings`.

## Cleanup beyond names

Renaming alone would leave options that do nothing, two switches for one job and
defaults that change with the overload. Each option class in scope was reviewed
against the code that consumes it, one format family at a time: HTML, Markdown,
PDF, image and rendering, native saves, and the other writers. The review found
297 problems:

| Family | Ignored | Duplicate | Parity | Defaults | Validation | State | Shape |
| --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: |
| HTML | 10 | 19 | 2 | 6 | 6 | 5 | 5 |
| Markdown | 7 | 14 | 5 | 7 | 6 | 5 | 6 |
| PDF | 8 | 12 | 4 | 5 | 4 | 4 | 6 |
| Image and rendering | 16 | 18 | 9 | 6 | 7 | 5 | 8 |
| Native saves and router | 8 | 11 | 4 | 4 | 5 | 5 | 6 |
| Other writers (Email, CSV, data, XML) | 5 | 13 | 7 | 7 | 2 | 3 | 8 |

Most of them repeat a handful of patterns, so the fix is a set of rules applied
everywhere, plus the concrete changes listed after them.

### Bugs found along the way

These are wrong today, whatever the naming. Each one gets a regression test.

- Word to PDF: `WordPdfExportOptions.Clone()` drops `FailOnLoss`, so
  `SaveAsPdf(path)`, `ToPdfAsync` and both `SaveAsPdfAsync` overloads never fail
  on loss. The ODT wrapper inherits the same gap.
- PDF page images: `PdfPageRenderOptions.Dpi` divides by 72 while `TargetDpi`
  uses the base 96 units per inch, so `TargetDpi = 144` renders at 108 DPI.
- `AccessDocument.Save()` back to its own path throws, because it uses the
  default `FailIfExists` policy.
- The converter router drops `PowerPointSave.Password` and
  `SignatureMutationPolicy` on native routes. `OfficeConversionOptions.CsvSave`
  is never read. Setting any per-route option drops `OutputProfile`.
- Several page setups are ignored:
  - The page size and margins in a nested `PdfOptions` are ignored by Word,
    PowerPoint and HTML to PDF; Excel honours them.
  - `MarkdownPdfExportOptions.ShowPageNumbers` is ignored whenever `PdfOptions`
    is set.
- The default changes with the overload:
  - `SaveAsHtml(path, null)` writes a full document titled from the first
    heading, while the stream overload and `ToHtml(null)` write a fragment
    titled "Document".
  - `WordDocument.SaveAsMarkdown(path, null)` switches images to files, while
    `new()` embeds them.
  - `CsvDocument.Save` with any options object resets the loaded dialect
    (delimiter, culture, encoding) to comma, invariant culture and UTF-8.
- Converters change their input or the caller's options:
  - Word to PDF runs `UpdateFields` on the caller's document.
  - Markdown to Word writes into the caller's `Template` document.
  - The public `OfficeImageExportOptions.EnsureAccepted` rewrites `Scale`,
    encoding resolution and shaping language.
  - Visio validates one shared options instance per page while pages render in
    parallel.
- Options that are never read: `MarkdownHtmlExportOptions.InjectToc*` (six
  properties), `RtfMarkdownExportOptions.InlineReaderOptions`,
  `VisioImageExportOptions.SvgTextAsPaths` and Excel image `SvgTextAsPaths`.
  `PdfPageRenderOptions` also ignores about ten inherited options, including
  `PageSelector`, `FailOnLoss`, `Progress` and the output limits.
- Options honoured on one path only:
  - `JupyterMarkdownExportOptions.PreserveMarkdownSource` is ignored by
    `ToMarkdown`.
  - `MarkdownSaveOptions.AllowLoss` is ignored by `ToMarkdown`, RTF and CHM.
  - Mbox mailbox conversion ignores `WriteManifest`.
  - CHM to EPUB forces image embedding off.
  - `PdfWordExportOptions.MaxPages` applies only in the visual lane.
- Switches that are OR'd or min'd together, so one can never turn the other off:
  - OneNote `EmbedImages` with its projection's flag, and Jupyter's two
    `FailOnLoss` flags.
  - Markdown to Word's `RemoteImageResolver` bypasses `AllowRemoteImages`.
  - The Excel formula-cache booleans exist on both save and calculation options.

### Rules

1. **One snapshot per call.** Every entry point copies the options once into an
   internal snapshot and works only on that copy. Every options type has one
   public `Clone()` that copies every member, deep-copies nested options, never
   validates and never throws. A test compares `Clone()` against every settable
   property by reflection, so a new property can't be missed. Per-call state
   moves to an internal context: diagnostic collectors, reports, caches, depth
   counters and resolved values. That state currently sits on HTML, Markdown,
   PDF and image options. Converters never change the caller's options or
   input document.
2. **One validation point.** Setters only store. `Validate()` runs on the
   snapshot at every entry point, before any work, and covers every limit and
   enum. Limits are positive. Null means "no limit" only where the property is
   documented as unbounded, never "use the default". Negative values never mean
   "unlimited" (Word, PowerPoint and Markdown to Word do that today). Nested
   options validate as part of their parent.
3. **`null` options equal `new()`, and `new()` equals the documented default.**
   Every overload of a converter gives the same output for the same options,
   whatever the destination. Profile factories that return `new()` unchanged
   are deleted. Where the named profile is what callers actually want, its
   values become the `new()` defaults. That applies to Word, Excel and
   PowerPoint HTML, whose every factory enables styles that `new()` leaves off.
4. **One owner per setting.** An option that a nested sub-step options type
   already has is not repeated at the top level. Flags are never OR'd or min'd
   together. The outer `FailOnLoss` is the only loss switch in a call. Page,
   slide, sheet and chapter selection always use `PageSelector`. That deletes
   `PageIndex`, `PageCount`, `PageSelection`, `SlideNumbers`, `SheetNames`,
   `ChapterIndex`/`ChapterCount` and the `pageIndex` method arguments, all of
   which the selector silently overrides today.
5. **The same entry points for every converter.** Each converter offers
   `To<Format>` and `SaveAs<Format>` (path and stream), each with an async
   form. All of them take the same options type, and its `CancellationToken` is
   the last parameter. The output format comes from the options, so
   format-first overloads (`ToImage(format, options)`) go. Encoding moves from
   method parameters (RTF, AsciiDoc and LaTeX saves) into the options. Where a
   converter is missing one of the standard methods, it is added: Access, IWork
   and Project async saves, `OneNoteNotebook.Save(Stream)`, path saves for
   Parquet and FA3 invoices, sync Jupyter saves, Email PDF, `ExcelChart` async
   images.
6. **One shape for related switches.**
   - Related booleans become a `[Flags]` enum when they toggle parts of one
     output: the Excel to PDF `UseWorksheet*` set, the PowerPoint, OneNote and
     RTF `Include*` content sets, and the Excel image hidden-content pair.
   - Mutually exclusive booleans become one enum: Excel formula caching,
     PDF-to-Word image import, CSV `NoClobber`/`Append`.
   - `bool?` tri-states become enums with an explicit `Auto` value.
   - A bool paired with a value becomes one nullable value
     (`ShowGridlines` + `GridlineColor`).
7. **Settable properties everywhere.** The Email store and writer options are
   built through constructors with up to 16 parameters and three overloads told
   apart by the first argument's type. They become settable properties like
   every other options type. The static `Default` instances go, and callers use
   `new()`.

### New shared pieces

| Piece | Replaces |
| --- | --- |
| `OfficeFileConflictPolicy` (`Fail`, `Replace`), one default (`Replace`), on every path save | `OverwriteExisting`, `NoClobber`, `Append`, `SaveWithConflictPolicy`, `OfficeConversionFileConflictPolicy`, `OfficePublicationPolicy`, positional `overwrite` arguments |
| `OfficeLimits` constants in Core: embedded image bytes, table rows, columns and cells, nesting depth, output bytes, pages | per-class constants that disagree for no reason (embedded images 1, 5, 8, 10, 16, 32 or 64 MiB; table rows 4,096 or 100,000; output 64, 128 or 256 MiB; pages 100 to 1,000) |
| `OfficeImageSourcePolicy`: local, remote and data-URI permissions, allowed folders and hosts, per-image and total byte limits, resolver | the separate Allow*, Allowed* and resolver members of Markdown to Word, PowerPoint and PDF, and the HTML import allow-lists |
| `MarkdownSaveOptions Output` on every *to-Markdown* options type | Markdown output settings that AsciiDoc, LaTeX, Jupyter, Word and OneNote can't set today, and the RTF and CHM encoding copies |
| `PdfCreateOptions.Metadata` (title, author, subject, keywords) and `PdfCreateOptions` text resources (font family, resource policy, text fallbacks) | the copies on Word, Excel, PowerPoint, Markdown, RTF, HTML, OneNote, Jupyter and PDF-from-EPUB options |
| `HtmlImportLimits`, composed by every HTML importer | the flat limit copies on HTML to Word, RTF, Markdown, Excel and PowerPoint |
| Email `EmailStoreSelection` and `EmailStoreOutput` groups | the same seven fields repeated in six store export and conversion options with different defaults |
| `IWorkWriteLimits`; one Google Workspace replace-options type; one signature-handling enum; one output-encryption shape (`Preserve`, `Remove`, `Set`) | three IWork, three Google and four signature or encryption variants |

### Types that merge or go

- PDF page images: `PdfPageRenderOptions`, `PdfPageDisplayOptions` and
  `PdfPagePrintOptions` merge into `PdfImageExportOptions`. The two render
  engines become one. Display and print become presets.
- Visio: `VisioPngSaveOptions` and `VisioSvgSaveOptions` merge into
  `VisioImageExportOptions`.
- Publisher loses `PublisherSvgOptions` and `ToSvg`, Project loses
  `ProjectReportWorkflow.ToSvg`/`ToPng`, and OneNote loses
  `OneNotePageBatchRenderingOptions`. In each case the regular image export
  already does the job.
- `OfficeDrawingRasterRenderOptions` becomes internal; drawings render through
  `OfficeImageExportOptions`. `OneNoteMarkdownProjection` becomes internal.
- `ReaderPdfOptions` keeps one `PdfLoadOptions` and no separate `Password`.
- Excel and PowerPoint to HTML get one options group per profile (semantic and
  visual review). Today each profile ignores most of the other's members.
- Smaller removals:
  - Word: `ExportFlatOpc`, folded into `Save` with `Format = FlatOpc`.
  - OpenDocument: `OdfDocument.Serialize`, which duplicates `ToBytes`.
  - The public `Profile`/`SharedProfile` bridges on the HTML exporters.
  - The trivial `Create*Profile` factories.
  - `HtmlConversionDocumentOptions.UntrustedDefaults`.
  - Duplicate pairs: `CsvSaveOptions.DelimiterText`, `CslRenderOptions.RequireNoDataLoss`
    and `OfficeMathRenderOptions.Dpi`.
- Shared XML pieces: OPML and DocBook share one XML save options type and one
  document-model limits group.

### Format-specific fixes

Each item below comes with the exact code location in the review notes.

- **HTML.** `HtmlConversionDocumentOptions.NormalizationOptions` shrinks to the
  four switches that are actually read. HTML importers stop repeating base URI,
  URL policies and limits that the source `HtmlConversionDocument` already owns.
  The HTML reader adapter stops overriding `InputEncoding`, `UseBodyContentsOnly`
  and `IncludeNormalizedHtml`. Word HTML resolves the document theme through the
  shared shell, as Excel and PowerPoint do. `OfficeDiffHtmlOptions` and
  OneNote's visual HTML use the shared document group instead of writing their
  own shell; the diff report hard-codes `lang="en"` today. Jupyter takes the
  caller's `MarkdownHtmlExportOptions` like OneNote does, instead of building
  its own.
- **Markdown.** Markdown to AsciiDoc and LaTeX save through their writers. The
  AsciiDoc and LaTeX writer options become one type. `Theme` with
  `ApplyDefaultTheme` (and PDF's `Style`) collapse into one `Theme`. Four shapes
  of unsupported-content handling become one enum. `WordMarkdownExportOptions.FontFamily`,
  which sets the code font, becomes `CodeFontFamily`. Word image sizing keeps
  only `ImageLayout`. Template targeting takes the target document as a
  parameter instead of an option.
- **PDF.** Neutral page styling is the default for every converter. Today, Word,
  Excel and PowerPoint switch theme defaults off, the other converters switch
  them on, and the neutral factory is internal. PDF-to-Excel and PDF-to-PowerPoint
  compose `PdfLogicalTableContinuationOptions` and `PdfPageRenderOptions`
  instead of copying their fields. Generation limits (pages, output bytes)
  live only on `PdfCreateOptions`. Encryption is set at save time only.
  `PdfLogicalTableTextExportOptions` keeps one entry family.
- **Images.** One density input: `Scale`, where 1 is 96 DPI in every format;
  `TargetDpi` goes. `MaxDegreeOfParallelism` works in every batch exporter
  through the shared batch processor, or the option is removed. Background is
  one non-null `BackgroundColor`. `OfficeChartImageExportOptions` sizes are final
  pixel sizes.
- **Native saves.** A path's extension and `Format` must agree, or the save
  throws, as the router already does. The Excel shared-strings switch exists
  once. `OfficeConversionOptions` takes EPUB settings as `EpubSave`, not as
  loose `EpubReaderProfile`/`EpubGrayscale`. Word to OpenDocument and Word to
  iWork accept the target's save options.
- **Email and data.** One loss default (fail) across store exports. One
  `MaxItems` default. Associated and orphaned items are excluded by default for
  every export. `OutlookRecurrenceIcsExportOptions` derives `TZID` from
  `TimeZone`. Data conversions use CRLF for every CSV output and one culture
  setting.

## Judgement calls for review

1. **`Max`, not `Maximum`.** `Max` is 85% of current use and matches .NET
   (`MaxDepth`, `MaxDegreeOfParallelism`). `Min` follows for symmetry.
2. **One loss switch.** `FailOnLoss` replaces `AllowLoss` and the loss enums.
   Two finer levels go away: OpenDocument's "fail on dropped or unsupported
   content but tolerate approximations" and Email's `Warn` versus `Allow`
   (which only changes a diagnostic's severity). Approximations stay in the
   report as informational entries and do not count as loss. Google Workspace
   keeps `FidelityPolicy`: it is a preflight before a remote API call, with an
   allow-list of diagnostic codes, not an output switch.
3. **Save options default to `FailOnLoss = true`.** Keeps today's blocking
   behaviour; PowerShell keeps `-AllowLoss`.
4. **`Theme` means `OfficeTheme` everywhere; the HTML stylesheet preset is
   `Style`.** That frees `Theme` for palette and typography in every format and
   lines HTML up with Markdown's existing `Style`. Markdown's
   `MarkdownVisualTheme` stays as Markdown's `Theme` type for now; replacing it
   with `OfficeTheme` is a separate change if its fields fit.
5. **The HTML group moves to Core** so `OfficeIMO.Markdown` (no `OfficeIMO.Html`
   reference) can compose it. The property keeps the name `DocumentOutput`.
6. **Word HTML loses `UseSharedDocumentShell`.** It only exists for pre-4.0
   output compatibility; Word HTML then uses the shared shell whenever default
   styles are on, like the other exporters. This changes Word HTML's default CSS.
7. **`DocumentTitleFallback` (PDF to HTML) goes.** `Title = null` already means
   "use the source title, else the format's fallback"; a caller who wants a
   different fallback sets `Title`.
8. **Cancellation is a method parameter only.** The 10 options types with a
   token lose it and their entry points gain a `CancellationToken` parameter
   where they lack one. `Progress` stays on options: there is no .NET
   convention for it and it would otherwise add overloads.
9. **Front matter is out of this pass.** Markdown front-matter handling
   (`RenderFrontMatter`, `FrontMatterRenderMode`, `FrontMatterRendering`) is how
   a Markdown source is read, with different value sets per target; it gets its
   own change if it should be unified.
10. **Images default to 96 DPI everywhere.** Default image output from PDF, Word,
    PowerPoint and OneNote gets a third larger (72 to 96 DPI). Project images get
    smaller (300 to 96 DPI). The alternative is a per-format scale, which is
    the inconsistency being removed.
11. **PDF output is neutral by default.** The default output of ODG, XPS, DjVu,
    Publisher, Visio, Markdown and OneNote to PDF loses the themed headings and
    colours. A theme becomes opt-in through `PdfCreateOptions.Theme`.
12. **`new()` is the profile callers actually use.** For Word, Excel and
    PowerPoint to HTML, `new()` takes the semantic profile's values: default
    styles, header row and font and list styles. Output with `new()` changes;
    output with the named profiles doesn't.
13. **Path saves replace existing files by default.** This matches .NET's
    `File.WriteAllBytes` and most current saves. Access, Publisher, Email store
    exports and Markdown to PowerPoint fail on an existing file today and will
    overwrite. Setting `FileConflict = Fail` keeps the old behaviour.
14. **Email store exports fail on loss and skip associated and orphaned items by
    default.** That changes PST conversion, which allows loss and includes those
    items today. Strict and minimal is the safer default for data that leaves the
    store.
15. **HTML to PDF has two entry shapes, options and `HtmlRenderRequest`.** The
    request carries the versioned render profile, media, surface, pagination and
    page set, and wraps `HtmlRenderOptions`. My recommendation is to keep the
    options overloads as the public entry, add the request axes to
    `HtmlPdfExportOptions` as an optional `Profile` plus page-set members, and
    build the request internally. This one needs Przemek's decision more than
    the others, because the request type is the newer design.
16. **`MaxDegreeOfParallelism` is implemented, not removed.** All batch image
    exporters go through the shared ordered batch processor. Today only OneNote,
    Visio and sync PDF honour it.

## Implementation order

1. Start from master after the API defaults change (#4368) and the PSWriteOffice
   folding (#4371) merge; neither renames export option members, but both touch
   the same files and cmdlets.
2. Core:
   - Move the HTML group and rename `OfficeVisualThemeKind`.
   - Add `OfficeImageExportMode`, `OfficeFileConflictPolicy`, `OfficeLimits` and
     `OfficeImageSourcePolicy`.
   - Add the reflection test that checks every options type's `Clone()`.
3. The work is too large for one reviewable PR, so it is split into one PR per
   format family. In order: image and rendering, PDF, HTML, Markdown, native
   saves and router, Email and the other writers. Each PR:
   - fixes its bugs from the list above, with regression tests first;
   - applies the rules and renames;
   - moves its callers: Tool, Studio, PSWriteOffice, website samples and
     `Build/DocumentationExamples`.
4. The limit renames go in as one mechanical commit, scripted from the
   inventory, in the PR that touches each package.
5. Regenerate the cmdlet docs and the synced README examples. Each PR adds its
   `MIGRATION.md` entries, with a rename table per package.
6. Add tests for every behaviour that is not a pure rename: the Excel heading
   switches, the Markdown shell defaults, Word HTML's shared shell, the
   collapsed loss levels, the new defaults above, and overload parity (the same
   options give the same output on every overload).
