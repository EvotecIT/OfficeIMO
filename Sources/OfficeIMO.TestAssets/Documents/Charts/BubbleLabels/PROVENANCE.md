# Bubble chart labels

`generate.py` writes `bubble-labels.pptx` with one chart per slide, using the package writer of the
`AutomaticColors` fixtures.

| Charts | Content |
| --- | --- |
| 1-14 | Each part of a label, all parts together, separators |
| 15-31 | Positions with short, long and large text and small bubbles |
| 32-36 | Bubble scale, size as width, fixed axes, labels at the edges of the plot |
| 37-45, 76 | Number formats of X, Y and size, linked, not linked and without a format |
| 46-53 | Missing, zero, negative and text values |
| 54-64 | Labels of single points, of the group and of several series |
| 65-69 | Text formatting, fill and outline, dark bubbles, gridlines and colours by point |
| 70-74 | Texts that need several lines |
| 75 | Display units |
| 77-78 | Scatter charts with X and Y values |
| 79-82 | Typed text and fields in labels that show no other part |

Microsoft PowerPoint 16.118 on macOS 27.2 exported the PDF reference. Its number separators follow the system's
region (`2,000`). It shows that:

- A label lists the series name, X, Y and size in this order, joined by `; ` or the stored separator. The percentage
  flag and a legend key without other parts show nothing.
- A label stands to the right of its bubble unless another position is stored, 5.5 points from the edge of the bubble.
- Its box is at most a fifth of the chart wide, with 3 points beside and 1.5 points above and below the text. Longer
  text wraps at spaces, and inside words that are wider than the box. Labels are moved to stay inside the chart.
- Linked labels and labels without a format show each part in the format of its own cell. A format of the label's own,
  `General` included, applies to X, Y and size alike.
- `General` shows ten digits at most.
- Y is divided by the display unit of its axis. X and size are not.
- A legend key is a small bubble before the text.
- A label of a single point or series has its own content, text, position and offset. The offset is a part of the chart's
  width and height, counted from where the label would stand.
- Typed text is shown even when the label turns all its parts off.
- Points without a bubble have no label. Labels change neither the axes nor the size of the bubbles.

Not drawn that way yet:

- Labels with fields or with text from cells are drawn with a warning, and refused in strict mode (chart 80).

Run `python3 Sources/OfficeIMO.TestAssets/Documents/Charts/BubbleLabels/generate.py` from the repository root to
recreate the presentation. To refresh the reference, open it in PowerPoint and export it as PDF.

The generator, presentation and reference use the repository's [MIT license](../../../../../LICENSE).
