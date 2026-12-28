# PowerPoint

Open work for exporting and converting presentations. The [PowerPoint support matrix](../officeimo.powerpoint-support-matrix.md), the [PDF export limits](../../Sources/OfficeIMO.PowerPoint.Pdf/README.md) and the [ODP conversion contract](../../Sources/OfficeIMO.PowerPoint.OpenDocument/README.md) describe current behavior.

## PDF and image export

- **SmartArt**: Draw SmartArt closer to PowerPoint when the file has no current stored drawing.
- **Reflections and bevels**: Draw the reflections, bevels and compound lines of shapes, which are reported today, checked against PowerPoint-produced pages.
- **Text effects**: Draw the gradients and reflections of letters, and curved text, which are reported today, and check the outlines, shadows and glows of letters against PowerPoint-produced pages.
- **Picture colors**: Apply the recoloring of pictures, such as grayscale, duotone, brightness and contrast.
- **Remaining preset shapes**: Draw curved and circular arrows, ribbons, scrolls, gears and the icons of action buttons. They are reported today: text boxes and pictures show in a rectangle, other shapes are left out.
- **Transparent pictures on shaded shapes**: Leave the transparent areas of a picture fill clear on the darker and lighter sides of cubes, cans and similar shapes, which are shaded as a whole today.
- **Two-color gradients**: Ease gradients between two colors as PowerPoint does, instead of changing the color evenly.
- **PPT rendering like PPTX**: Give PPT files the same PDF and image output as PPTX by closing gaps in the shared model. A corpus check compares page count and text with a natively saved PPTX and names the features PPT cannot carry.

## OpenDocument conversion

- **PowerPoint and ODP**: Carry over more fields, notes formatting, master layout, advanced shapes, media and animation timing. Check with files from several producers, and report every loss under strict conversion.
