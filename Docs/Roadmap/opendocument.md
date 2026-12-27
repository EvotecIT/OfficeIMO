# OpenDocument

Open work for ODT, ODS, ODP and Draw files. The [OpenDocument guide](../officeimo.opendocument-guide.md) describes the supported editing, and the [Draw PDF package](../../Sources/OfficeIMO.OpenDocument.Odg.Pdf/README.md) covers page export.

## Text, spreadsheets and presentations

- **Text boxes and drawings in ODT**: Carry over shapes and charts, boxes that hold drawings, notes or other boxes, borders on single sides, and the order in which boxes and pictures cover each other.
- **ODT backgrounds**: Keep tiled pictures behind pages, the backgrounds of sections, and page colors that change within a document.
- **ODT pages**: Give the pages after the first one their own paper size when a page style hands over to another, follow page styles that alternate over several pages, start endnotes on a page of their own, and move a picture that does not fit to the next page.
- **ODT lists and tables**: Match list numbering with very high start values, item overrides and levels that restart under a parent list, the width of nested and narrow tables, and the remaining symbol-font bullets.
- **ODS charts**: Convert stock, bubble and add-in charts, charts that mix series kinds, and charts whose value cells are empty.
- **ODS conditions**: Convert conditions on dates, color scales, data bars and icon sets.
- **ODS cell and header text**: Write dates in the language of the cell, percentages without their sign, the file name in headers, and the text of custom shapes.
- **Presentations to PDF**: Close the remaining text differences of ODP files, such as titles without a style, line height and list indents. Draw charts from their data instead of their words, text and shape shadows, outlined text, 3-D scenes and media poster frames.
- **Damaged and unusual files**: Open packages with duplicate parts, a missing media type or template types under a document name when their content is safe to read, and print sheets above the cell limit of the PDF export in parts.
- **LibreOffice object previews**: Draw the StarView metafiles that older OpenDocument files keep as the picture of an embedded object.
- **Speed and memory**: Measure style-heavy documents, wide and repeated tables, formula chains and bounded Reader extraction on Windows, Linux and macOS, including memory outside .NET. Assess streaming package output before adopting a new writer.

## Draw diagrams and shapes

- **Connector routing**: Extend [connector routing](../officeimo.opendocument-guide.md#connector-routing) to groups that contain connectors, custom glue points on groups, and paths through gaps between group members.
- **Captions and transforms**: Match other producers for [wrapped captions](../officeimo.opendocument-guide.md#draw-line-and-connector-labels), combined list, tab and rotation insets, stored routes, automatic end attachments, skewed or matrix-transformed frames, and which layers print.
- **Custom shapes**: Leave the overlap of crossing outlines empty in PowerPoint files, as ODF does, turn square and elliptical gradients by their angle, and draw extruded shapes with their depth, text on a path and turned text of [enhanced geometry](../officeimo.opendocument-guide.md#draw-enhanced-geometry), and add 3-D scenes and measure lines.
- **Lines and markers**: Check line markers on unevenly scaled shapes, so caps and marker positions match LibreOffice.
- **Gradients and transparency**: Draw square and rectangular gradients as nested boxes, and extended and SVG gradients. Add group opacity, opacity gradients and shadows, and keep gradients correct when a shape is transformed.
- **Images**: Crop SVG images, draw the SVG pictures that the PDF export still refuses or paints black, open flat files that hold one damaged picture, and keep image density when other applications resave the file.
- **Page backgrounds**: Add hatches, repeat and scale modes, opacity gradients, vector images and negative or relative margins to [page backgrounds](../officeimo.opendocument-guide.md#draw-page-backgrounds), with authoring controls.
- **Placement checks**: Compare [master artwork](../officeimo.opendocument-guide.md#draw-master-artwork), corner radii, fill rules, opacity, mirrored images, nested groups and off-page coordinates with drawings rendered by other producers.

## Draw text

- **Fields**: Support [field kinds](../officeimo.opendocument-guide.md#draw-fields) beyond page, date, time and document properties, with more languages and calendars. Confirm that linked fields and number formats survive a LibreOffice resave.
- **Text layout**: Match native wrapping, alignment, margins and font metrics for complex scripts, font fallback, rectangle labels and unwrapped text, including spans inside hyperlinks, which the tested LibreOffice build drops.
- **Lists and tabs**: Extend [list labels](../officeimo.opendocument-guide.md#draw-list-labels) and [tab stops](../officeimo.opendocument-guide.md#draw-tab-stops) with right-to-left text, consecutive numbering, image labels, named number formats, styled leaders, and combined list and indent layouts on more shapes.
- **Text opacity**: Extend [text opacity](../officeimo.opendocument-guide.md#draw-text-opacity) to paragraph and hyperlink styles, list labels, automatic window colors and separately colored underlines.
- **Whitespace**: Check [paragraph whitespace](../officeimo.opendocument-guide.md#paragraph-whitespace) with files from other producers, including empty legacy fields, spacing at style boundaries and wrapping at nonbreaking spaces.
- **Fitting and box size**: Extend [text shrinking](../officeimo.opendocument-guide.md#draw-text-fitting) to lists with tabs, and [text-box sizing](../officeimo.opendocument-guide.md#draw-text-box-sizing) with relative and pixel limits, more flow modes, and growth combined with shrinking.
- **Advanced typography**: Support advanced typography, and report what is lost when a target format cannot hold it.

## Draw pages and conversion

- **Copying pages and masters**: Copy [pages and masters](../officeimo.opendocument-guide.md#copy-a-page-from-another-drawing) that contain editable embedded objects, forms, animations, tracked changes, named text or table definitions, or external files. Check drawings with mixed page sizes in more applications.
- **Master artwork editing**: Edit animation and embedded objects on [master pages](../officeimo.opendocument-guide.md#draw-master-artwork), and check the results with other producers and LibreOffice.
- **Captions and PDF pages**: Compare font metrics, automatic fitting and text-area defaults of [image captions](../officeimo.opendocument-guide.md#draw-image-captions) and Draw PDF pages with more producers.
- **Selecting content**: Extend Reader and conversion options for drawings beyond page limits and layer selection.
- **Files and scale**: Add drawings from more producers, extend schema checks to more artwork, and measure large drawings on each supported platform. External applications used for checking stay out of the shipped packages.
