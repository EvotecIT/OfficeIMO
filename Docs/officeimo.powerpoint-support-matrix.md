# OfficeIMO PowerPoint support matrix

Last reviewed: 2026-12-04

This matrix lists what `OfficeIMO.PowerPoint` does with each PresentationML capability in `.pptx`, `.pptm` and `.potx` presentations. It covers the engine's own package layer; no Open XML SDK or Office installation is involved. A cell reads `Yes` only when a test or a runnable example exercises that operation. The [legacy PPT contract](Compatibility/generated/powerpoint-legacy-ppt.md) covers `.ppt`, and the [PowerPoint guide](officeimo.powerpoint-guide.md) shows the APIs with examples.

Columns:

- **Create**: the public API writes the feature into a new or loaded presentation.
- **Read**: a typed API exposes the feature on a loaded presentation.
- **Edit**: the public API changes or removes an existing instance.
- **Preserve**: the feature survives load and save unchanged when the caller doesn't touch it.

`Partial` means a useful subset with the limit named in the last column. `No` means there is no public API for that operation.

## Presentation and slides

| Capability | Create | Read | Edit | Preserve | API and limits |
| --- | --- | --- | --- | --- | --- |
| Presentations | Yes | Yes | Yes | Yes | `PowerPointDocument.Create` with an optional theme or template, `Load`, `Save`, `SaveCopy`, `ToBytes`, synchronous and asynchronous. Unchanged presentations save without altering their parts. |
| Slide size | Yes | Yes | Yes | Yes | `SlideSize` presets and custom sizes. Existing content isn't rescaled when the size changes. |
| Add and remove slides | Yes | Yes | Yes | Yes | `AddSlide` by layout index, name or type; `RemoveSlide` also removes links that point to the slide. |
| Duplicate and reorder slides | Yes | n/a | Yes | Yes | `DuplicateSlide`, `MoveSlide`; charts and their workbooks are copied with the slide. |
| Hide slides | Yes | Yes | Yes | Yes | `Hide`, `Show`, `Hidden`. |
| Copy slides between presentations | Yes | n/a | Yes | Yes | `ImportSlide`, `AddSlides`, `ExportSlide`; a layout with no match in the target brings its master and theme along. |
| Sections | Yes | Yes | Partial | Yes | `AddSection`, `RenameSection`, `GetSections`; sections follow slide moves. Sections can't be removed. |
| Custom shows | Yes | Yes | Yes | Yes | `AddCustomShow`, rename, remove, and add, insert, move or remove slides in a show. |
| Templates | Yes | Yes | Yes | Yes | `PowerPointTemplate.CreateDocument` and `Inspect` turn a `.potx` into an editable presentation; saving to a `.potx` path writes a template. |

## Masters, layouts and themes

| Capability | Create | Read | Edit | Preserve | API and limits |
| --- | --- | --- | --- | --- | --- |
| Slide masters and layouts | Yes | Yes | Yes | Yes | `SlideMasters`, `Layouts`, `AddSlideMaster`, `AddLayout`, `Duplicate`, `Remove` with a replacement layout, placeholder bounds, text styles and margins, master shapes. |
| Applying a layout | Yes | Yes | Yes | Yes | `SetLayout`, `Layout`, `GetLayoutInfo`. |
| Placeholders | Yes | Yes | Yes | Yes | `AddTitle`, `AddTextToPlaceholder`, `GetPlaceholder`, `Placeholders`, `BindToPlaceholder`. |
| Theme colours and fonts | Yes | Yes | Yes | Yes | `SetThemeColor`, `SetThemeFonts` per master or for all masters, by script. |
| Applying a theme | Yes | Yes | Yes | Yes | `ApplyTheme` with an `OfficeTheme` keeps master and layout content. Importing a `.thmx` file isn't supported. |
| Backgrounds | Yes | Yes | Yes | Yes | Solid colour, two-stop linear gradient, picture and no fill; `GetBackground`, `ClearBackground`. Pattern backgrounds are reported as an unsupported kind. |
| Headers and footers | Partial | Partial | Partial | Yes | Footer, date and slide number placeholders can be created on layouts and filled with slide-number and date fields. The per-slide and whole-presentation header and footer settings can't be read or switched on and off. |

## Shapes and text

| Capability | Create | Read | Edit | Preserve | API and limits |
| --- | --- | --- | --- | --- | --- |
| Preset shapes | Yes | Yes | Yes | Yes | `AddShape` with any preset geometry, `AddRectangle`, `AddEllipse`, `AddLine`. Adjustment handles have no typed API. |
| Custom geometry | Yes | Partial | No | Yes | `AddCustomGeometry`; on a loaded shape only the presence of custom geometry is reported. Gradient fills and filled even-odd paths are rejected. |
| Solid fill and transparency | Yes | Yes | Yes | Yes | `FillColor`, `FillTransparency`. |
| Gradient, picture and pattern fill | No | No | Partial | Yes | Existing fills are kept, and their transparency can be changed; they can't be authored or read. |
| Outline | Yes | Yes | Yes | Yes | Colour, width, dash, transparency and arrowheads. Compound lines, caps and joins have no typed API. |
| Effects | Yes | Partial | Yes | Yes | Shadow, glow, soft edges, blur and reflection can be set and cleared; their parameters aren't readable. 3-D bevel and rotation aren't exposed. |
| Rotation and flip | Yes | Yes | Yes | Yes | `Rotation`, `HorizontalFlip`, `VerticalFlip`. |
| Groups | Yes | Yes | Yes | Yes | `GroupShapes`, `UngroupShape`, typed access to children, alignment within the group. |
| Connectors | Yes | Yes | Yes | Yes | `AddConnector` with glue to connection sites; glued connectors follow shape moves. |
| Z-order | Yes | Yes | Yes | Yes | `BringToFront`, `SendToBack`, `BringForward`, `SendBackward`. |
| Alt text and reading order | Yes | Yes | Yes | Yes | `AltText`, `Title`, `Decorative`, `ReadingOrder`, `InspectAccessibility`. |
| Text boxes and runs | Yes | Yes | Yes | Yes | `AddTextBox`, paragraphs and runs with bold, italic, underline, strikethrough, colour, highlight, baseline, spacing and capitalization; Markdown input through `AddMarkdown`. |
| Paragraph formatting | Yes | Yes | Yes | Yes | Alignment, indents, levels, line spacing, space before and after, tab stops, right-to-left. |
| Bullets and numbering | Yes | Yes | Yes | Yes | Bullets, numbering schemes, start values, bullet size and font. Picture bullets aren't authored. |
| Autofit, insets and anchoring | Yes | Yes | Yes | Yes | `SetTextAutoFit`, `SetTextMargins`, `TextVerticalAlignment`. The engine doesn't compute the shrink-on-overflow scale; PowerPoint recalculates it. |
| Vertical text | Partial | Partial | Partial | Yes | `TextDirection` writes and reads every vertical mode. Only the legacy `.ppt` path has tests for it. |
| Text columns | No | No | No | No | Not exposed and not covered by a round-trip test. |
| Find and replace | n/a | Yes | Yes | Yes | `ReplaceText` and `ReplaceAll` across text boxes, tables and runs, with match-case options. |

## Tables, charts and SmartArt

| Capability | Create | Read | Edit | Preserve | API and limits |
| --- | --- | --- | --- | --- | --- |
| Tables | Yes | Yes | Yes | Yes | `AddTable`, `AddTableSlides` for data that spans slides, data binding, rows and columns added and removed. |
| Merged cells | Yes | Yes | Yes | Yes | `MergeCells`; merges follow row and column changes. There is no separate unmerge. |
| Table styles | Yes | Yes | Yes | Yes | Built-in styles by ID or name, with header row, total row, first and last column and banding options. Custom table styles can't be authored. |
| Cell borders, fill and padding | Yes | Yes | Yes | Yes | Per-edge borders with dashes, fills, padding and alignment. Diagonal borders aren't exposed. |
| Column widths and row heights | Yes | Yes | Yes | Yes | Exact, by ratio and evenly distributed. |
| Charts | Partial | Yes | Yes | Yes | Column, bar, line and area (clustered, stacked and 100%), pie, doughnut, scatter, bubble, radar, and combo charts with a secondary axis. Titles, axes, legends, data labels, trendlines and series formatting; `UpdateData` on authored and loaded charts. 3-D, stock, surface, pie-of-pie and the newer chart types (funnel, waterfall, box and whisker, treemap, sunburst) throw `NotSupportedException`; existing ones are preserved. |
| SmartArt | Partial | Yes | Partial | Yes | Seven layouts (list, process, cycle, hierarchy, relationship, matrix and pyramid) with node text edits and topology changes that keep their meaning. Custom layouts accept text edits only. |

## Pictures, media and embedded content

| Capability | Create | Read | Edit | Preserve | API and limits |
| --- | --- | --- | --- | --- | --- |
| Pictures | Yes | Yes | Yes | Yes | `AddImage` from files, streams and shared assets; SVG with a PNG fallback; `UpdateImage` replaces the bytes. WebP isn't accepted. |
| Crop and picture adjustments | Yes | Yes | Yes | Yes | Crop by ratio, `FitToBox`, `ResetCrop`, greyscale, black and white, luminance and recolour. |
| Extract pictures | n/a | Yes | n/a | Yes | `GetImageBytes`, content type. |
| Video and audio | Yes | Yes | Yes | Yes | Embedded and linked media with playback options; `GetData`, `UpdateData`, `UpdateLink`. A poster frame can be supplied when adding a video but not read or changed later. |
| Hyperlinks | Yes | Yes | Yes | Yes | External URLs and jumps to slides on shapes and text runs, with tooltips; links follow slide moves. |
| Other click actions | Partial | Partial | Partial | Yes | Custom-show jumps and click sounds can be set. Next, previous, first and last slide, end show, run program and run macro actions are read and kept but can't be authored. |
| OLE objects | Partial | Yes | Yes | Yes | `AddOleObject`, `AddLinkedOleObject`, `OleObjects`, `GetData`, `UpdateData`, `UpdateLink`. Linked objects are covered by a PPTX round trip; embedded objects are covered only when saved as `.ppt`. |
| Embedded fonts | No | No | No | Yes | Kept unchanged; fonts can't be embedded, listed or removed. |

## Notes, review and playback

| Capability | Create | Read | Edit | Preserve | API and limits |
| --- | --- | --- | --- | --- | --- |
| Speaker notes | Yes | Yes | Yes | Yes | `Notes.Text`, `Paragraphs`, `SetParagraphs`, `GetSpeakerNotesText`. Notes master editing is limited. |
| Classic comments | Yes | Yes | Yes | Yes | `AddClassicComment`, `GetClassicComments`, author, text, position and removal. |
| Modern comments | Yes | Yes | Yes | Yes | `AddModernComment`, replies, status and removal. Comments are anchored to the slide, not to a shape or text range. |
| Transitions | Yes | Yes | Yes | Yes | About 60 transitions including Morph, with speed, duration, advance on click or after a time, and sounds. Newer transitions outside the enumeration are preserved. |
| Animations | Partial | Yes | Partial | Yes | Classic entrance effects (fade, wipe, zoom, blinds, dissolve and others) with build order and after-effects, motion paths, rotation and commands can be added, timed and removed; `InspectAnimations` reads the full timeline. Emphasis and exit effects, triggers and other sequences are preserved but not authored. |

## Protection, macros and properties

| Capability | Create | Read | Edit | Preserve | API and limits |
| --- | --- | --- | --- | --- | --- |
| Password to open | Yes | Yes | Yes | Yes | `PowerPointSaveOptions.Password` and `PowerPointLoadOptions.Password`. A presentation loaded with a password stays encrypted with it when `Password` is left unset on save; set it to `null` to remove encryption or to another value to change it. |
| Password to modify | No | No | No | Yes | Kept unchanged; it can't be set, read or removed. |
| Macros | Yes | Yes | Yes | Yes | `.pptm` round trips; `ReadVbaProject`, `SetVbaProject`, `RemoveVbaProject`, `SignVbaProject`. Macros are never executed. |
| Document properties | Yes | Yes | Yes | Yes | Core and extended properties. Custom properties have no API. |

## Output

| Capability | Status | API and limits |
| --- | --- | --- |
| Images | Yes | `SaveAsImages`, `ToImages` and per-slide or per-chart export to PNG, SVG and other raster formats, built into the package. |
| Other formats | Yes | PDF, HTML, OpenDocument, Keynote and Google Slides through the sibling packages; `.ppt` loads into the same model and saves within its [documented subset](Compatibility/generated/powerpoint-legacy-ppt.md). |
