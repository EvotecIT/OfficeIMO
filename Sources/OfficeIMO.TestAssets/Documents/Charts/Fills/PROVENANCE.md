# Chart fills

`generate.py` writes `fills.docx` with one chart per page, using the package writer of the `AutomaticColors` fixtures and a
picture of its own.

| Pages | Content |
| --- | --- |
| 1-6 | The 54 preset patterns |
| 7-10 | Circle, rectangle and shape gradients around the centre and the corners, with and without a tile rectangle |
| 11-12 | Pie and doughnut slices |
| 13-16 | Areas |
| 17-20 | Large and small markers, and picture markers |
| 21-24 | Stretched, stacked, scaled and tiled pictures on columns and bars, also below zero |
| 25-27 | Fills of negative bars with and without `invertIfNegative` |
| 28 | Bubbles |
| 29-33 | The chart and plot area |
| 34 | A gradient that follows the shape of slices |

`microsoft-word-16.118-fills.pdf` is the export of Microsoft Word 16.118 on macOS 27.2. It shows that:

- One pixel of a pattern is one point. Patterns are aligned to the page and not to the shape. The lines of `dnDiag`, `upDiag`
  and `diagCross` have soft edges; all other patterns consist of whole pixels.
- Circles stay round in any shape. The last one goes around the box of the gradient, which is twice as large as the shape
  when the focus is in a corner and the file has its tile rectangle. Rectangles always end at the edges of the shape.
- A gradient that follows the shape consists of rectangles in a rectangle, of smaller slices in a pie slice, and of circles
  elsewhere.
- The picture of a picture marker keeps its own size, whatever the marker size. Its legend key fits it into the marker.
- Stacked pictures are as wide as the bar and start at the axis, also below it. Tiled pictures start at the top left of the bar.
- An inverted pattern swaps its colours and an inverted gradient runs the other way. A picture stays as it is.

Not drawn as in the export: Word leaves the slice of more than half a circle on page 34 without a fill, and turns the
rectangles of a chart area whose focus is in a corner (pages 30 and 33) into bands. The slice is drawn like
the others, and the rectangles as PowerPoint draws them, from the corner across the whole chart area.

Run `python3 Sources/OfficeIMO.TestAssets/Documents/Charts/Fills/generate.py` from the repository root to recreate the
document. To compare, open it in Word and save it as PDF.

The generator, picture and document use the repository's [MIT license](../../../../../LICENSE).
