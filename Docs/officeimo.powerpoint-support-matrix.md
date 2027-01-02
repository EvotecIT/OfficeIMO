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
| Duplicate and reorder slides | Yes | n/a | Yes | Yes | `DuplicateSlide`, `MoveSlide`; charts and their workbooks, SmartArt, embedded files and ink are copied with the slide, and with a shape or group copied by `Duplicate`. Saving separates objects that share a part. |
| Hide slides | Yes | Yes | Yes | Yes | `Hidden`. |
| Copy slides between presentations | Yes | n/a | Yes | Yes | `ImportSlide`, `AddSlides`, `ExportSlide`; a layout with no match in the target brings its master and theme along. |
| Compare presentations | n/a | Yes | n/a | n/a | `ComparePresentation` lists added, removed and moved slides, and the shapes and notes that changed on each slide. Masters, layouts, transitions and animations are not compared. |
| Merge two people's changes | Yes | n/a | Yes | n/a | `MergeChanges(ancestor, incoming)` combines two changed copies of a presentation into a new one. Slides and shapes both added are kept, with the local notes master when both added the first notes. Text or shapes both changed are reported in `OfficeMergeConflictException`. Signed presentations are refused. |
| Shape ids | n/a | n/a | Yes | Yes | Saving gives new shapes a lasting id (`a16:creationId`) in a presentation whose shapes already have them, and keeps existing ids. |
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
| Gradient, picture and pattern fill | Yes | Partial | Yes | Yes | `Fill` on shapes, text boxes and table cells accepts `OfficeShapeFill` gradients, pictures and patterns. A fill with details the model cannot express, such as a colour transform or picture effect, reads as its closest description. Assigning that value back within the same slide keeps the original markup. |
| Outline | Yes | Yes | Yes | Yes | Colour, width, dash, transparency and arrowheads. Compound lines, caps and joins have no typed API. |
| Effects | Yes | Yes | Yes | Yes | Read local effect parameters as read-only objects with `ShadowEffect`, `GlowEffect`, `SoftEdgeRadius`, `BlurEffect` and `ReflectionEffect`. Clearing an effect returns its property to null. Shadow and glow opacity includes the colour alpha and ranges from 0 to 1. Inherited effects and complex colour transforms are outside this model. 3-D bevel and rotation aren't exposed. |
| Rotation and flip | Yes | Yes | Yes | Yes | `Rotation`, `HorizontalFlip`, `VerticalFlip`. |
| Groups | Yes | Yes | Yes | Yes | `GroupShapes`, `UngroupShape`, typed access to children, alignment within the group. |
| Connectors | Yes | Yes | Yes | Yes | `AddConnector` with glue to connection sites; glued connectors follow shape moves. |
| Z-order | Yes | Yes | Yes | Yes | `BringToFront`, `SendToBack`, `BringForward`, `SendBackward`. |
| Alt text and reading order | Yes | Yes | Yes | Yes | `AltText`, `Title`, `Decorative`, `ReadingOrder`, `InspectAccessibility`. |
| Text boxes and runs | Yes | Yes | Yes | Yes | `AddTextBox`, paragraphs and runs with bold, italic, underline, strikethrough, colour, highlight, baseline, spacing and capitalization; Markdown input through `AddMarkdown`. |
| Paragraph formatting | Yes | Yes | Yes | Yes | Alignment, indents, levels, line spacing, space before and after, tab stops, right-to-left. PDF and slide images place tabs as PowerPoint does and hang commas and full stops of Japanese and Chinese text over the end of a line. |
| Bullets and numbering | Yes | Yes | Yes | Yes | Bullets, numbering schemes, start values, bullet size and font. Picture bullets aren't authored. |
| Autofit, insets and anchoring | Yes | Yes | Yes | Yes | `TextAutoFit`, `TextMargins`, `TextVerticalAlignment`. Saving stores the shrink-on-overflow scale and the height of rectangular boxes that grow with their text for boxes whose `TextAutoFit` was set; the height of boxes with text in columns or turned text is left to PowerPoint. PDF and slide images draw a stored scale and line spacing reduction as PowerPoint does, in whole point sizes, and fit shrinking text without one in PowerPoint's steps. |
| Vertical text | Yes | Yes | Yes | Yes | `TextDirection` reads, writes and clears all seven DrawingML modes on text boxes. This covers PPTX editing and preservation. PDF and slide images draw every mode: text turned by 90 or 270 degrees, upright East Asian letters, and stacked letters in even steps, where PowerPoint's own steps vary with the letter. |
| Text columns | Yes | Yes | Yes | Yes | `TextColumnCount` and `TextColumnSpacing` on text boxes. PDF and slide images fill one column after the other. |
| Find and replace | n/a | Yes | Yes | Yes | `ReplaceText` and `ReplaceAll` across text boxes, tables and runs, with match-case options. |

## Tables, charts and SmartArt

| Capability | Create | Read | Edit | Preserve | API and limits |
| --- | --- | --- | --- | --- | --- |
| Tables | Yes | Yes | Yes | Yes | `AddTable`, `AddTableSlides` for data that spans slides, data binding, rows and columns added and removed. |
| Merged cells | Yes | Yes | Yes | Yes | `MergeCells`; merges follow row and column changes. There is no separate unmerge. |
| Table styles | Yes | Yes | Yes | Yes | Built-in styles by ID or name, with header row, total row, first and last column and banding options. Custom table styles can't be authored. |
| Cell borders, fill and padding | Yes | Yes | Yes | Yes | Per-edge borders with dashes, fills, padding and alignment. Diagonal borders aren't exposed. |
| Column widths and row heights | Yes | Yes | Yes | Yes | Exact, by ratio and evenly distributed. |
| Charts | Yes | Yes | Yes | Yes | Column, bar, line and area (clustered, stacked and 100%), pie, doughnut, scatter, bubble, radar, 3-D column, bar, line, area and pie, combos, stock, surface and wireframe (3-D or contour), pie-of-pie and bar-of-pie. For stock, supply high, low and close in order, optionally preceded by open. Split pies take one series. Funnel, waterfall, box and whisker, treemap and sunburst use ChartEx. `AddChart` embeds a workbook for each new chart. Imported charts can lack a writable workbook. For advanced charts, `InspectImportedContent().NativeChartType` identifies the original type separately from the export projection. For imported advanced charts, use `UpdateData` with the same series count only when `InspectImportedContent().Support` is `EditableAndRenderable`, `EditableWithProjectedRendering` or `EditableWithoutRendering`. Image and PDF export draw waterfall, funnel, histogram, Pareto, box and whisker, treemap and sunburst charts with one or several series, report simplified projections for classic advanced charts and report the other ChartEx layouts, which they skip, by name. |
| SmartArt | Yes | Yes | Yes | Yes | List, process, cycle, hierarchy, relationship, matrix and pyramid support text edits and compatible changes to the node tree. `ChevronProcess` shows handoffs, `VerticalProcess` fits narrow columns and `HorizontalList` places peers side by side. These three layouts have fixed topology. Editing `NodeTexts[index]` updates both the data model and cached drawing. After a label or size change, diagrams are laid out by the layout definition in the file, pictures included. With a definition that cannot be followed, the cached shapes keep their places and get the new labels. Other custom layouts accept text edits only. |

## Pictures, media and embedded content

| Capability | Create | Read | Edit | Preserve | API and limits |
| --- | --- | --- | --- | --- | --- |
| Pictures | Yes | Yes | Yes | Yes | `AddImage` from files, streams and shared assets; SVG with a PNG fallback; `ReplaceImage` replaces the bytes. WebP isn't accepted. |
| Crop and picture adjustments | Yes | Yes | Yes | Yes | Crop by ratio, `FitToBox`, `ResetCrop`, greyscale, black and white, luminance and recolour. |
| Extract pictures | n/a | Yes | n/a | Yes | `ToBytes`, `OpenRead`, content type. |
| Video and audio | Yes | Yes | Yes | Yes | Embedded and linked media with playback options; `ToBytes`, `OpenRead`, `ReplaceData`, `UpdateLink`. `ReplacePosterImage` replaces a video's poster frame. |
| Hyperlinks | Yes | Yes | Yes | Yes | External URLs and jumps to slides on shapes and text runs, with tooltips; links follow slide moves. |
| Other click actions | Yes | Yes | Yes | Yes | `ClickAction` and `HoverAction` take `PowerPointAction`: next, previous, first, last and last viewed slide, end show, run program, run macro, a slide or a URL. Custom-show jumps and click sounds can be set. |
| OLE objects | Yes | Yes | Yes | Yes | `AddEmbeddedObject`, `AddLinkedObject`, `EmbeddedObjects`, `GetData`, `UpdateData`, `UpdateLink`, `PreviewImage` and `PreviewImage(image, format)`. A new object gets a picture that names its content until a preview is set. Embedded and linked objects are covered by a PPTX round trip. PDF, images and HTML with the `VisualReview` profile draw the picture stored with an object. |
| Embedded fonts | Yes | Yes | Yes | Yes | `EmbedFont`, `EmbeddedFonts` and `RemoveEmbeddedFont`. Faces are written uncompressed; faces PowerPoint stored compressed or obfuscated are listed and kept, but `GetFontData` returns null for them. Fonts whose licence forbids embedding are refused. |

## Notes, review and playback

| Capability | Create | Read | Edit | Preserve | API and limits |
| --- | --- | --- | --- | --- | --- |
| Speaker notes | Yes | Yes | Yes | Yes | `Notes.Text`, `Paragraphs`, `SetParagraphs`. Notes master editing is limited. |
| Classic comments | Yes | Yes | Yes | Yes | `slide.AddClassicComment`, `ClassicComments`, author, text, position and removal. |
| Modern comments | Yes | Yes | Yes | Yes | `slide.AddComment`, `Comments`, replies, status and removal. Comments are anchored to the slide, not to a shape or text range. |
| Transitions | Yes | Yes | Yes | Yes | About 60 transitions including Morph, with speed, duration, advance on click or after a time, and sounds. Newer transitions outside the enumeration are preserved. |
| Animations | Yes | Yes | Yes | Yes | Classic entrance effects (fade, wipe, zoom, blinds, dissolve and others) with build order and after-effects, emphasis effects (spin, grow and shrink, transparency, pulse), exit effects (disappear, fade, wipe, dissolve, zoom), motion paths, rotation and commands can be added, timed and removed. Emphasis and exit effects join the main sequence, or a trigger shape's sequence through `PowerPointTimelineOptions.Trigger`, and PowerPoint's animation pane lists them. Entrance, motion and rotation effects are in the main sequence as well. Command actions without a trigger stay under the timeline root and are not in the animation pane. `InspectAnimations` reads the full timeline. |

## Protection, macros and properties

| Capability | Create | Read | Edit | Preserve | API and limits |
| --- | --- | --- | --- | --- | --- |
| Password to open | Yes | Yes | Yes | Yes | `PowerPointSaveOptions.Password` and `PowerPointLoadOptions.Password`. A presentation loaded with a password stays encrypted with it when `Password` is left unset on save; set it to `null` to remove encryption or to another value to change it. |
| Password to modify | Yes | Yes | Yes | Yes | `ModifyPassword` (SHA-512, or `null` to remove), `HasModifyPassword` and `VerifyModifyPassword`. This isn't encryption; PowerPoint still opens the presentation read-only. |
| Macros | Yes | Yes | Yes | Yes | `.pptm` round trips; `GetVbaProject`, `SetVbaProject`, `RemoveVbaProject`, `SignVbaProject`. Macros are never executed. |
| Document properties | Yes | Yes | Yes | Yes | Core and extended properties, and `CustomProperties` for text, number, date, Boolean and binary custom properties. |

## Output

| Capability | Status | API and limits |
| --- | --- | --- |
| Images | Yes | `SaveAsImages`, `ToImages` and per-slide or per-chart export to PNG, SVG and other raster formats, built into the package. |
| Other formats | Yes | PDF, HTML, OpenDocument, Keynote and Google Slides through the sibling packages; `.ppt` loads into the same model and saves within its [documented subset](Compatibility/generated/powerpoint-legacy-ppt.md). |

## What a PPT file cannot carry

A `.ppt` file loads into the same model as a `.pptx` file and is drawn by the same code, so its slides, text, bullets, tables, groups and pictures give the same images and PDF pages. Tables, merged cells and the fills, borders and text of their table styles are saved as editable tables. The PowerPoint 97-2003 format has no place for the features below, so saving a deck that uses them as `.ppt` stops by default and names what would be lost. With `LossPolicy = OfficeLossPolicy.Report` the file is saved with the reductions below, and the report lists them.

| Feature | In a `.ppt` file saved with accepted loss |
| --- | --- |
| Charts and SmartArt | A picture, or an embedded object with a preview picture. |
| Different borders on the two sides of one cell edge, double cell borders | The table stays editable with the closest border, and the wider of two different ones is kept. A table with diagonal borders is a picture. |
| Shrink text on overflow | The text gets the reduced size it shows, in whole points, and does not shrink further when it is edited. Text is not made smaller than a quarter of its size, and text that no smaller size makes fit keeps its full size. |
| Glows, soft edges, inner shadows and scaled or slanted shadows | Pictures below the shape or in its fill. An outline covers the inner shadow that falls on it. A group with soft edges becomes one picture, unless it holds tables, charts, diagrams, objects, media or links, or shapes that reach beyond its frame. Glows and scaled or slanted shadows of animated shapes, soft edges of animated groups, inner shadows of groups, bevels and reflections are not stored. |
| Gradient outlines | The average color of the gradient. An outline of 3 to 144 points on a shape that is not animated, but not a line or connector, is a picture below the shape, which keeps its text. |
| Letters with outlines, gradients, patterns or effects | The text stays editable in one color: the average of a gradient, the foreground of a pattern, or the outline color of letters without a fill. In a shape without a fill, a picture below the text shows the shadows and glows of its letters, and one in front of it their outlines. Neither follows later edits of the text. Transparent letters get the color they show over the fill of their shape or a slide of one color. |
| Custom geometry and shapes newer than PowerPoint 2003 | Stored as freeform shapes, also for shapes whose adjustments the format does not have. Lighter and darker parts of such a shape are in the picture that fills it. |
| Warped text (WordArt curves) | Stored as ordinary text. |
| Pattern fills | Keep their pattern and colors. PowerPoint draws the patterns of `.ppt` files at another size. |
| Tiled, cropped or recolored background pictures and pattern backgrounds | Only solid, gradient and stretched picture backgrounds are stored. |
| Embedded video | Only links to video files are stored. |
| Sections, threaded comments and custom XML | Not stored. |
| Newer transitions | Only the transitions of PowerPoint 97-2003 are stored. |

## Editing a PPT file that PowerPoint wrote

Moving or resizing a shape, picture or table, or changing text, its formatting and links, or a table cell, adds the changed records to the end of the presentation stream and updates the record that points to the latest save. The other records stay byte for byte as PowerPoint stored them, including content OfficeIMO does not read.

| Edit | What is saved |
| --- | --- |
| Position and size | Only the anchor of the shape. A connector attached to a moved shape follows it. For SmartArt this is the area its shapes cover with their outlines, which can be a few points larger than the frame PowerPoint shows. |
| Text | The new text with the formatting it had. Text that is replaced as a whole takes the formatting of its first character. |
| Formatting of text | Only the changed character and paragraph settings. The others, including those OfficeIMO does not read, stay with their letters. |
| Links in text | Added, changed and removed links. A link shows in the link color of the slide, because a PPT file cannot tell it to keep the color of its text. |
| Table cells | The text, formatting, links, fill, margins, anchor and direction of a cell, in the shape that draws it. PowerPoint 2007 and later also keep an Open XML copy of the table and show that one, so the copy gets the same edits, a new position and a new size included. Rows get higher when their new text needs it. A new or changed text with a picture bullet or a sound, or with a link to a slide when the first slide has another number than 1, cannot be stated in the copy, which is then left out: PowerPoint shows the cells as they are, without the table style. |
| Cell borders | Solid and dashed borders. A line that serves several cells is split when only some of them change. A table whose borders are the outlines of its cells keeps them: changing one, also in a new row, is refused. |
| Rows, columns and merged cells | Added and removed rows and columns, row heights, column widths, and merged and split cells, in the shapes and in the Open XML copy. Cells that stay keep their shapes. New ones start as a copy of the cell they resemble. |
| Formatting of cells that a merged cell hides | Kept in the Open XML copy, without inner borders, text fit and pattern fills. Tables without such a copy lose it. |
| Table style options, and text in cells that a merged cell hides | Refused. |
| Double cell borders, diagonal borders, and picture or pattern fills of cells | Refused when they are new, because a binary table stores them only in another form or not at all. |

A refused save names the slide and shape and the reason. Embedded objects stay in the file and can be moved. Changing the data or display settings of one, or saving a file that has linked objects, ActiveX controls, macros, linked media or external links, needs `LossPolicy = OfficeLossPolicy.Report`.

Linked objects, ActiveX controls and linked media in a `.ppt` file are kept when the file is saved as `.ppt` again, but they are not drawn.
