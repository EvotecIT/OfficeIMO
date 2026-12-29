# PowerPoint

Open work for exporting and converting presentations. The [PowerPoint support matrix](../officeimo.powerpoint-support-matrix.md), the [PDF export limits](../../Sources/OfficeIMO.PowerPoint.Pdf/README.md) and the [ODP conversion contract](../../Sources/OfficeIMO.PowerPoint.OpenDocument/README.md) describe current behavior.

## PDF and image export

- **SmartArt**: Draw SmartArt closer to PowerPoint when the file has no current stored drawing.
- **Reflections and bevels**: Draw the reflections, bevels and compound lines of shapes, which are reported today, checked against PowerPoint-produced pages.
- **Text effects**: Draw the gradients and reflections of letters, and curved text, which are reported today, and check the outlines, shadows and glows of letters against PowerPoint-produced pages.
- **Two-color gradients**: Ease gradients between two colors as PowerPoint does, instead of changing the color evenly.
- **Long words in table cells**: Break a word that is wider than its table cell in slide images, as PowerPoint does, instead of shortening it with dots.
- **PPT and PPTX side by side**: Save the same decks from PowerPoint as PPT and PPTX and compare page count, text and pages, because the test decks have no such pairs yet.
- **Drawings in saved PPT files**: Write strongly scaled or slanted shadows, inner shadows, glows, soft edges, SmartArt, letters with outlines or gradients, and the lighter and darker parts of adjusted shapes. Saving 86 test decks as PPT visibly changes 61 of 1002 slides, 42 of them only by a slight shift, mostly charts kept as pictures.
- **SmartArt in saved PPT files**: Write SmartArt made by PowerPoint as a picture of its stored drawing. It is left out today, on 1 of the 1002 slides.
- **Shrunk text in saved PPT files**: Work out the reduced text size when a deck asks for shrinking without storing the size, which 4 of the 1002 slides do.
- **Editing PPT files from PowerPoint**: Save a moved shape or changed title in a PPT file that PowerPoint wrote. Several such files are refused today to avoid losing content.

## OpenDocument conversion

- **PowerPoint and ODP**: Carry over more fields, notes formatting, master layout, advanced shapes, media and animation timing. Check with files from several producers, and report every loss under strict conversion.
