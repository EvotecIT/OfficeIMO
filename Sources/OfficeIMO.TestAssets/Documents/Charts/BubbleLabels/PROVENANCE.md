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
- Points without a bubble have no label. Labels change neither the axes nor the size of the bubbles.

Not drawn that way yet:

- A legend key is left out of the label with a warning (charts 7 and 12).
- Labels that differ between series or points are drawn alike with a warning, and refused in strict mode
  (charts 56-59, 61 and 64).
- Bubble charts with stored axis limits, gridlines of the X axis, display units or colours by point are refused, with
  and without labels (charts 34, 35, 68, 69 and 75), and so are series with missing or negative sizes,
  missing X or Y values and X values stored as text (charts 46 and 48-53).

Run `python3 Sources/OfficeIMO.TestAssets/Documents/Charts/BubbleLabels/generate.py` from the repository root to
recreate the presentation. To refresh the reference, open it in PowerPoint and export it as PDF.

The generator, presentation and reference use the repository's [MIT license](../../../../../LICENSE).
