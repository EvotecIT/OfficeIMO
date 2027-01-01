# PowerPoint

Open work for exporting and converting presentations. The [PowerPoint support matrix](../officeimo.powerpoint-support-matrix.md), the [PDF export limits](../../Sources/OfficeIMO.PowerPoint.Pdf/README.md) and the [ODP conversion contract](../../Sources/OfficeIMO.PowerPoint.OpenDocument/README.md) describe current behavior.

## PDF and image export

- **Created SmartArt hierarchies**: Say in the layout definition where the lines between the levels bend. Without that, Office and our exports draw the bend at the edge of the upper box instead of midway.
- **Reflections, depth and bevel materials**: Draw the reflections, compound lines, depth and turned views of shapes, and bevels of metal, plastic and other materials or under other lights, which are reported today, checked against PowerPoint-produced pages.
- **Text effects**: Draw the gradients and reflections of letters, and curved text, which are reported today, and check the outlines, shadows and glows of letters against PowerPoint-produced pages.
- **PPT and PPTX side by side**: Save the same decks from PowerPoint as PPT and PPTX and compare page count, text and pages, because the test decks have no such pairs yet.
- **Effects in saved PPT files**: Keep bevels, the gradients and transparency of letters, and the exact theme colors of some fills. Saving 88 test decks as PPT visibly changes 34 of 1030 slides, 30 of them with charts kept as pictures.
- **Shape details in saved PPT files**: Keep shapes with soft edges at their exact size. Keep the hole of an adjusted donut, the rings of block arcs and no-smoking signs, and the corner of a rounded callout beside its pointer, which PowerPoint shows a few points off.
- **Placeholders in saved PPT files**: Leave out the empty title placeholders that a slide without them gets. Keep the size of text that shrinks to fit. Find out why text in a placeholder without a place in the layout moves up by a few points.
- **More edits in PPT files from PowerPoint**: Save changed table cells, and changed formatting or links of titles and body text, in a PPT file that PowerPoint wrote. They are refused today to avoid losing content.

## OpenDocument conversion

- **PowerPoint and ODP**: Write text that shrinks to fit its box, picture bullets, right margins and tab stops. Carry over more fields, notes formatting, master layout, advanced shapes, media and animation timing. Check with files from several producers, and report every loss under strict conversion.
