# OfficeIMO PowerPoint support matrix

Last reviewed: 2026-12-08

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
| Hide slides | Yes | Yes | Yes | Yes | `Hidden`. |
| Copy slides between presentations | Yes | n/a | Yes | Yes | `ImportSlide`, `AddSlides`, `ExportSlide`; a layout with no match in the target brings its master and theme along. |
| Sections | Yes | Yes | Yes | Yes | `AddSection`, `RenameSection`, `RemoveSection`, `MoveSection`, `GetSections`; sections follow slide moves, and a removed section's slides join the neighbouring section unless they are deleted with it. |
| Custom shows | Yes | Yes | Yes | Yes | `AddCustomShow`, rename, remove, and add, insert, move or remove slides in a show. |
| Templates | Yes | Yes | Yes | Yes | `PowerPointTemplate.Inspect` reads a template and `PowerPointDocument.Create` with `Template` turns a `.potx` into an editable presentation; saving to a `.potx` path writes a template. |

## Masters, layouts and themes

| Capability | Create | Read | Edit | Preserve | API and limits |
| --- | --- | --- | --- | --- | --- |
| Slide masters and layouts | Yes | Yes | Yes | Yes | `SlideMasters`, `Layouts`, `AddSlideMaster`, `AddLayout`, `Duplicate`, `Remove` with a replacement layout, placeholder bounds, text styles and margins, master shapes. |
| Applying a layout | Yes | Yes | Yes | Yes | `SetLayout`, `Layout`, `GetLayoutInfo`. |
| Placeholders | Yes | Yes | Yes | Yes | `AddTitle`, `AddTextToPlaceholder`, `GetPlaceholder`, `Placeholders`, `BindToPlaceholder`. |
| Theme colours and fonts | Yes | Yes | Yes | Yes | `SetThemeColor`, `SetThemeFonts` per master or for all masters, by script. |
| Applying a theme | Yes | Yes | Yes | Yes | `ApplyTheme` with an `OfficeTheme` keeps master and layout content. Importing a `.thmx` file isn't supported. |
| Backgrounds | Yes | Yes | Yes | Yes | Solid colour, two-stop linear gradient, picture and no fill; `GetBackground`, `ClearBackground`. Pattern backgrounds are reported as an unsupported kind. |
| Headers and footers | Yes | Yes | Yes | Yes | `ApplyHeaderFooter` for every slide (optionally skipping title slides), `PowerPointSlide.HeaderFooter` for one slide, and `NotesHeaderFooter` and `HandoutHeaderFooter` read and switch the footer, date, slide number and header with their text. Footer, date and slide number placeholders can also be created on layouts. |

## Shapes and text

| Capability | Create | Read | Edit | Preserve | API and limits |
| --- | --- | --- | --- | --- | --- |
| Preset shapes | Yes | Yes | Yes | Yes | `AddShape` with any preset geometry, `AddRectangle`, `AddEllipse`, `AddLine`. Adjustment handles have no typed API. |
| Custom geometry | Yes | Partial | Partial | Yes | `AddCustomGeometry`, the `CustomGeometry` property (arcs read as curves) and `CustomGeometry(geometry)`; `AdjustmentValues` and `SetAdjustmentValue` for preset shapes. Gradient fills and filled even-odd paths of more than one contour are rejected. Reading `CustomGeometry`, and the fluent edit that starts from it, throws `NotSupportedException` for an outline of several paths, one positioned by guides rather than plain coordinates, or a path that isn't filled and stroked; `CustomGeometry(geometry)` replaces any outline. |
| Solid fill and transparency | Yes | Yes | Yes | Yes | `FillColor`, `FillOpacity`. |
| Gradient, picture and pattern fill | Yes | Partial | Yes | Yes | `Fill` on shapes, text boxes and table cells takes `PowerPointGradientFill` (linear, circular, rectangular and shape-following), `PowerPointPictureFill` (stretched or tiled) and `PowerPointPatternFill`, and reads them back. A fill the model can't describe exactly, such as a pattern or gradient in a transformed theme colour or a picture with colour effects or several transparencies, reads as `PowerPointFillKind.Unsupported`: its colours can't be inspected or edited, and assigning it back within its own slide, layout or master keeps it unchanged. |
| Outline | Yes | Yes | Yes | Yes | Colour, width, dash, transparency and arrowheads. Compound lines, caps and joins have no typed API. |
| Effects | Yes | Partial | Yes | Yes | Shadow, glow, soft edges, blur and reflection can be set and cleared; shadow and glow strength is an `opacity` from 0 to 1. Their parameters aren't readable. 3-D bevel and rotation aren't exposed. |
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
| Text columns | Yes | Yes | Yes | Yes | `TextColumnCount` and `TextColumnSpacing` on text boxes. |
| Find and replace | n/a | Yes | Yes | Yes | `ReplaceText` and `ReplaceAll` across text boxes, tables and runs, with match-case options. |

## Tables, charts and SmartArt

| Capability | Create | Read | Edit | Preserve | API and limits |
| --- | --- | --- | --- | --- | --- |
| Tables | Yes | Yes | Yes | Yes | `AddTable`, `AddTableSlides` for data that spans slides, data binding, rows and columns added and removed. |
| Merged cells | Yes | Yes | Yes | Yes | `MergeCells`; merges follow row and column changes. There is no separate unmerge. |
| Table styles | Yes | Yes | Yes | Yes | Built-in styles by ID or name, with header row, total row, first and last column and banding options. Custom table styles can't be authored. |
| Cell borders, fill and padding | Yes | Yes | Yes | Yes | Per-edge borders with dashes, fills, padding and alignment. Diagonal borders aren't exposed. |
| Column widths and row heights | Yes | Yes | Yes | Yes | Exact, by ratio and evenly distributed. |
| Charts | Partial | Yes | Yes | Yes | Column, bar, line and area (clustered, stacked and 100%), pie, doughnut, scatter, bubble, radar, 3-D column, bar, line, area and pie, and combo charts with a secondary axis. Titles, axes, legends, data labels, trendlines and series formatting; `UpdateData` on authored and loaded charts. Stock, surface, pie-of-pie and the newer chart types (funnel, waterfall, box and whisker, treemap, sunburst) throw `NotSupportedException`; existing ones are preserved. |
| SmartArt | Partial | Yes | Partial | Yes | Seven layouts (list, process, cycle, hierarchy, relationship, matrix and pyramid) with node text edits and topology changes that keep their meaning. Custom layouts accept text edits only. |

## Pictures, media and embedded content

| Capability | Create | Read | Edit | Preserve | API and limits |
| --- | --- | --- | --- | --- | --- |
| Pictures | Yes | Yes | Yes | Yes | `AddImage` from files, streams and shared assets; SVG with a PNG fallback; `ReplaceImage` replaces the bytes. WebP isn't accepted. |
| Crop and picture adjustments | Yes | Yes | Yes | Yes | Crop by ratio, `FitToBox`, `ResetCrop`, greyscale, black and white, luminance and recolour. |
| Extract pictures | n/a | Yes | n/a | Yes | `ToBytes`, `OpenRead`, content type. |
| Video and audio | Yes | Yes | Yes | Yes | Embedded and linked media with playback options; `ToBytes`, `OpenRead`, `ReplaceData`, `UpdateLink`. `ReplacePosterImage` replaces a video's poster frame. |
| Hyperlinks | Yes | Yes | Yes | Yes | External URLs and jumps to slides on shapes and text runs, with tooltips; links follow slide moves. |
| Other click actions | Yes | Yes | Yes | Yes | `ClickAction` and `HoverAction` take `PowerPointAction`: next, previous, first, last and last viewed slide, end show, run program, run macro, a slide or a URL. Custom-show jumps and click sounds can be set. |
| OLE objects | Yes | Yes | Yes | Yes | `AddEmbeddedObject`, `AddLinkedObject`, `EmbeddedObjects`, `GetData`, `UpdateData`, `UpdateLink`, `PreviewImage` and `PreviewImage(image, format)`. Embedded and linked objects are covered by a PPTX round trip. |
| Embedded fonts | Yes | Yes | Yes | Yes | `EmbedFont`, `EmbeddedFonts` and `RemoveEmbeddedFont`. Faces are written uncompressed; faces PowerPoint stored compressed or obfuscated are listed and kept, but `GetFontData` returns null for them. Fonts whose licence forbids embedding are refused. |

## Notes, review and playback

| Capability | Create | Read | Edit | Preserve | API and limits |
| --- | --- | --- | --- | --- | --- |
| Speaker notes | Yes | Yes | Yes | Yes | `Notes.Text`, `Paragraphs`, `SetParagraphs`. Notes master editing is limited. |
| Classic comments | Yes | Yes | Yes | Yes | `slide.AddClassicComment`, `ClassicComments`, author, text, position and removal. |
| Modern comments | Yes | Yes | Yes | Yes | `slide.AddComment`, `Comments`, replies, status and removal. Comments are anchored to the slide, not to a shape or text range. |
| Transitions | Yes | Yes | Yes | Yes | About 60 transitions including Morph, with speed, duration, advance on click or after a time, and sounds. Newer transitions outside the enumeration are preserved. |
| Animations | Yes | Yes | Yes | Yes | Classic entrance effects (fade, wipe, zoom, blinds, dissolve and others) with build order and after-effects, emphasis effects (spin, grow and shrink, transparency, pulse), exit effects (disappear, fade, wipe, dissolve, zoom), motion paths, rotation and commands can be added, timed and removed. Emphasis and exit effects join the main sequence, or a trigger shape's sequence through `PowerPointTimelineOptions.Trigger`, and PowerPoint's animation pane lists them. Classic entrance effects and motion, rotation and command actions without a trigger stay under the timeline root: they play, but the animation pane doesn't list them. `InspectAnimations` reads the full timeline. |

## Protection, macros and properties

| Capability | Create | Read | Edit | Preserve | API and limits |
| --- | --- | --- | --- | --- | --- |
| Password to open | Yes | Yes | Yes | Yes | `PowerPointSaveOptions.Password` and `PowerPointLoadOptions.Password`. A presentation loaded with a password stays encrypted with it when `Password` is left unset on save; set it to `null` to remove encryption or to another value to change it. |
| Password to modify | Yes | Yes | Yes | Yes | `ModifyPassword` (SHA-512, or `null` to remove), `HasModifyPassword` and `VerifyModifyPassword`. This isn't encryption; PowerPoint still opens the presentation read-only. |
| Macros | Yes | Yes | Yes | Yes | `.pptm` round trips; `ReadVbaProject`, `SetVbaProject`, `RemoveVbaProject`, `SignVbaProject`. Macros are never executed. |
| Document properties | Yes | Yes | Yes | Yes | Core and extended properties, and `CustomProperties` for text, number, date, Boolean and binary custom properties. |

## Output

| Capability | Status | API and limits |
| --- | --- | --- |
| Images | Yes | `SaveAsImages`, `ToImages` and per-slide or per-chart export to PNG, SVG and other raster formats, built into the package. |
| Other formats | Yes | PDF, HTML, OpenDocument, Keynote and Google Slides through the sibling packages; `.ppt` loads into the same model and saves within its [documented subset](Compatibility/generated/powerpoint-legacy-ppt.md). |
