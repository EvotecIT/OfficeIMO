# Charts in Word drawing canvases

`generate.py` writes `charts-in-canvases.docx` with one case per page, using the package writer of the `AutomaticColors`
fixtures:

| Page | Content |
| --- | --- |
| 1 | A chart between two shapes |
| 2 | A canvas with a background and an outline, beside a text box, a picture and a turned shape |
| 3 | A canvas in front of the text, at its place on the page |
| 4 | A canvas that the text runs around |
| 5 | A chart in a group in the canvas, shown at twice its size |
| 6 | A chart and a shape that pass the edges of the canvas |
| 7 | A canvas in front of the text over one behind it |

Microsoft Word 16.118.1 on macOS 27.2.1 leaves out a chart that stands directly in a canvas (`wpc:graphicFrame`), and drops
it when it saves the document. It draws one in a group in the canvas. `charts-in-canvas-groups.docx` therefore holds the
same pages with each chart in a group of the chart's own size, and Word exported the PDF reference from that file. It
shows that:

- The content of a canvas is placed from the corner of the canvas in its own size and drawn in document order.
- The background and outline of the canvas lie behind its content.
- Content that passes the edges is not cut off.

Run `python3 Sources/OfficeIMO.TestAssets/Documents/Charts/WordCanvas/generate.py` from the repository root to recreate
the documents. To refresh the reference, open `charts-in-canvas-groups.docx` in Word and export it as PDF.

The generator, documents and reference use the repository's [MIT license](../../../../../LICENSE).
