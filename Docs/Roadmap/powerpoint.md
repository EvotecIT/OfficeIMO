# PowerPoint

Open work for exporting and converting presentations. The [PowerPoint support matrix](../officeimo.powerpoint-support-matrix.md), the [PDF export limits](../../Sources/OfficeIMO.PowerPoint.Pdf/README.md) and the [ODP conversion contract](../../Sources/OfficeIMO.PowerPoint.OpenDocument/README.md) describe current behavior.

## PDF and image export

- **SmartArt**: Follow the layout definitions of hierarchies, organization charts and pyramids, and definitions with pictures, when a diagram has no current stored drawing. Take text colors that Office leaves out of a stored drawing from the color definition.
- **Reflections, depth and bevel materials**: Draw the reflections, compound lines, depth and turned views of shapes, and bevels of metal, plastic and other materials or under other lights, which are reported today, checked against PowerPoint-produced pages.
- **Text effects**: Draw the gradients and reflections of letters, and curved text, which are reported today, and check the outlines, shadows and glows of letters against PowerPoint-produced pages.
- **PPT and PPTX side by side**: Save the same decks from PowerPoint as PPT and PPTX and compare page count, text and pages, because the test decks have no such pairs yet.
- **Drawings in saved PPT files**: Write letters with outlines or gradients, gradient lines, soft edges of groups, and the lighter and darker parts of adjusted shapes. Saving 86 test decks as PPT visibly changes 43 of 1002 slides, mostly charts kept as pictures.
- **More edits in PPT files from PowerPoint**: Save changed table cells, and changed formatting or links of titles and body text, in a PPT file that PowerPoint wrote. They are refused today to avoid losing content.

## OpenDocument conversion

- **PowerPoint and ODP**: Write text that shrinks to fit its box, the size and bold text that a placeholder takes from its layout, picture bullets, right margins and tab stops. Carry over more fields, notes formatting, master layout, advanced shapes, media and animation timing. Check with files from several producers, and report every loss under strict conversion.
