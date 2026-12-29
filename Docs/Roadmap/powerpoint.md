# PowerPoint

Open work for exporting and converting presentations. The [PowerPoint support matrix](../officeimo.powerpoint-support-matrix.md), the [PDF export limits](../../Sources/OfficeIMO.PowerPoint.Pdf/README.md) and the [ODP conversion contract](../../Sources/OfficeIMO.PowerPoint.OpenDocument/README.md) describe current behavior.

## PDF and image export

- **SmartArt**: Lay out diagrams from other programs by the layout definition in the file when it has no current stored drawing. Only the layouts that OfficeIMO writes are laid out today.
- **Reflections and bevels**: Draw the reflections, bevels and compound lines of shapes, which are reported today, checked against PowerPoint-produced pages.
- **Text effects**: Draw the gradients and reflections of letters, and curved text, which are reported today, and check the outlines, shadows and glows of letters against PowerPoint-produced pages.
- **Two-color gradients**: Ease gradients between two colors as PowerPoint does, instead of changing the color evenly.
- **Long words in table cells**: Break a word that is wider than its table cell in slide images, as PowerPoint does, instead of shortening it with dots.
- **PPT and PPTX side by side**: Save the same decks from PowerPoint as PPT and PPTX and compare page count, text and pages, because the test decks have no such pairs yet.
- **Drawings in saved PPT files**: Write letters with outlines or gradients, gradient lines, soft edges of groups, and the lighter and darker parts of adjusted shapes. Saving 86 test decks as PPT visibly changes 43 of 1002 slides, mostly charts kept as pictures.
- **More edits in PPT files from PowerPoint**: Save changed table cells, and changed formatting or links of titles and body text, in a PPT file that PowerPoint wrote. They are refused today to avoid losing content.

## OpenDocument conversion

- **PowerPoint and ODP**: Carry over more fields, notes formatting, master layout, advanced shapes, media and animation timing. Check with files from several producers, and report every loss under strict conversion.
