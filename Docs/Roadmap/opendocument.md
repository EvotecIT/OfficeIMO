# OpenDocument

Open work for ODT, ODS, ODP and Draw files. The [OpenDocument guide](../officeimo.opendocument-guide.md) describes the supported editing, and the [Draw PDF package](../../Sources/OfficeIMO.OpenDocument.Odg.Pdf/README.md) covers page export.

## Text, spreadsheets and presentations

- **More real-world files**: Check ODT, ODS and ODP conversion with files from several producers that use nested styled tables and lists, multilingual text, charts, page and slide layout, and annotations. Compare content and rendered pages; strict conversion must report every unsupported structure.
- **PDF export**: Improve inherited styles, page and master layout, advanced drawings, charts, media poster frames, nested inline content and page breaks, compared with pages produced by office suites.
- **LibreOffice object previews**: Draw the StarView metafiles that older OpenDocument files keep as the picture of an embedded object.
- **Speed and memory**: Measure style-heavy documents, wide and repeated tables, formula chains and bounded Reader extraction on Windows, Linux and macOS, including memory outside .NET. Assess streaming package output before adopting a new writer.

## Draw diagrams and shapes

- **Connector routing**: Extend [connector routing](../officeimo.opendocument-guide.md#connector-routing) to groups that contain connectors, custom glue points on groups, and paths through gaps between group members.
- **Captions and transforms**: Match other producers for [wrapped captions](../officeimo.opendocument-guide.md#draw-line-and-connector-labels), combined list, tab and rotation insets, stored routes, automatic end attachments, skewed or matrix-transformed frames, and which layers print.
- **Custom shapes**: Support more [enhanced geometry](../officeimo.opendocument-guide.md#draw-enhanced-geometry), including further path commands, several paint sets, equations and modifiers, controls outside the canvas, and text areas.
- **Lines and markers**: Check line markers on curves and unevenly scaled shapes, and extend dash definitions, so dashes, caps and marker positions match LibreOffice.
- **Gradients and transparency**: Draw ellipsoid, square and rectangular gradients, fixed bands, and extended and SVG gradients. Add group opacity and opacity gradients, and keep gradients correct when a shape is transformed.
- **Images**: Crop SVG images and keep image density when other applications resave the file.
- **Page backgrounds**: Add further gradient kinds, hatches, repeat and scale modes, opacity gradients, vector images and negative or relative margins to [page backgrounds](../officeimo.opendocument-guide.md#draw-page-backgrounds), with authoring controls.
- **Placement checks**: Compare [master artwork](../officeimo.opendocument-guide.md#draw-master-artwork), corner radii, fill rules, opacity, mirrored images, nested groups and off-page coordinates with drawings rendered by other producers.

## Draw text

- **Fields**: Support [field kinds](../officeimo.opendocument-guide.md#draw-fields) beyond page, date, time and document properties, with more languages and calendars. Confirm that linked fields and number formats survive a LibreOffice resave.
- **Text layout**: Match native wrapping, alignment, margins and font metrics for complex scripts, font fallback, rectangle labels and unwrapped text, including spans inside hyperlinks, which the tested LibreOffice build drops.
- **Lists and tabs**: Extend [list labels](../officeimo.opendocument-guide.md#draw-list-labels) and [tab stops](../officeimo.opendocument-guide.md#draw-tab-stops) with right-to-left text, consecutive numbering, image labels, named number formats, styled leaders, and combined list and indent layouts on more shapes.
- **Text opacity**: Extend [text opacity](../officeimo.opendocument-guide.md#draw-text-opacity) to paragraph and hyperlink styles, list labels, automatic window colors and separately colored underlines.
- **Whitespace**: Check [paragraph whitespace](../officeimo.opendocument-guide.md#paragraph-whitespace) with files from other producers, including empty legacy fields, spacing at style boundaries and wrapping at nonbreaking spaces.
- **Fitting and box size**: Extend [text shrinking](../officeimo.opendocument-guide.md#draw-text-fitting) with stretching and lists with tabs, and [text-box sizing](../officeimo.opendocument-guide.md#draw-text-box-sizing) with relative and pixel limits, more flow modes, and growth combined with shrinking.
- **Advanced typography**: Support advanced typography, and report what is lost when a target format cannot hold it.

## Draw pages and conversion

- **Copying pages and masters**: Copy [pages and masters](../officeimo.opendocument-guide.md#copy-a-page-from-another-drawing) that contain editable embedded objects, forms, animations, tracked changes, named text or table definitions, or external files. Check drawings with mixed page sizes in more applications.
- **Master artwork editing**: Edit animation and embedded objects on [master pages](../officeimo.opendocument-guide.md#draw-master-artwork), and check the results with other producers and LibreOffice.
- **Captions and PDF pages**: Compare font metrics, automatic fitting and text-area defaults of [image captions](../officeimo.opendocument-guide.md#draw-image-captions) and Draw PDF pages with more producers.
- **Selecting content**: Extend Reader and conversion options for drawings beyond page limits and layer selection.
- **Files and scale**: Add drawings from more producers, extend schema checks to more artwork, and measure large drawings on each supported platform. External applications used for checking stay out of the shipped packages.
