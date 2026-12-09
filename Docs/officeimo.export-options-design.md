# Export and conversion options in 4.0

OfficeIMO 4.0 is the one breaking release. Before it, each package named its
export options on its own, so the same idea had several names: a fragment is
`Fragment`, `FragmentOnly`, `Kind = Fragment` or `EmitDocumentShell = false`
depending on the converter, and a size limit starts with `Max` in one package
and `Maximum` in the next. This document fixes one name per concept, says which
concepts live in shared option groups, and lists the renames that follow.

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

## Implementation order

1. Start from master after the API defaults change (#4368) and the PSWriteOffice
   folding (#4371) merge; neither renames export option members, but both touch
   the same files and cmdlets.
2. Core: move the HTML group, add `OfficeImageExportMode`, rename
   `OfficeVisualThemeKind`.
3. One commit per format family (HTML exporters, Markdown, PDF, OpenDocument,
   Email, image and Visio, save options, text writers), each with its callers:
   Tool, Studio, PSWriteOffice, website samples, `Build/DocumentationExamples`.
4. Limit renames as one mechanical commit, scripted from the inventory.
5. Regenerate cmdlet docs and synced README examples; add `MIGRATION.md`
   entries with a rename table per package.
6. Tests for the new Excel switches and for each behaviour that is not a pure
   rename: the Markdown shell defaults, Word HTML's shared shell, the collapsed
   loss levels.
