# PowerPoint

Open work for exporting and converting presentations. The [PowerPoint support matrix](../officeimo.powerpoint-support-matrix.md), the [PDF export limits](../../Sources/OfficeIMO.PowerPoint.Pdf/README.md) and the [ODP conversion contract](../../Sources/OfficeIMO.PowerPoint.OpenDocument/README.md) describe current behavior.

## PDF and image export

- **SmartArt**: Draw SmartArt closer to PowerPoint when the file has no current stored drawing.
- **Inherited autofit**: Apply text autofit settings that a shape inherits from its layout or master.
- **Shapes and effects**: Draw grouped and uncommon shapes, shadows, transparency and advanced effects closer to PowerPoint, checked against PowerPoint-produced pages. Static output doesn't play animation or media.
- **PPT rendering like PPTX**: Give PPT files the same PDF and image output as PPTX by closing gaps in the shared model. A corpus check compares page count and text with a natively saved PPTX and names the features PPT cannot carry.

## OpenDocument conversion

- **PowerPoint and ODP**: Carry over more fields, notes formatting, master layout, advanced shapes, media and animation timing. Check with files from several producers, and report every loss under strict conversion.
