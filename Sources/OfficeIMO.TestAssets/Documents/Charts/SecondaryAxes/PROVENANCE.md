# Secondary value axes

`generate.py` writes `secondary-axes.pptx` with one chart per slide, using the package writer of the `AutomaticColors`
fixtures. Charts 1-16 have columns and a line, charts 17-32 have bars on both axes.

| Charts | Content |
| --- | --- |
| 1-5, 17-21 | Automatic, missing and coloured axis lines with tick marks |
| 6-8, 22-24 | Text of its own on both axes, the secondary one and the primary one |
| 9-13, 25-29 | Labels that are off or low, and deleted axes |
| 14-15, 30-31 | Gridlines of the secondary axis |
| 16, 32 | Axis titles |

Microsoft PowerPoint 16.118 on macOS 27.2 exported the PDF reference. It shows that:

- Each value axis has its own line, tick marks, text and gridlines. Neither takes anything from the other.
- When one value axis is deleted, both groups are drawn against the scale of the other.
- Low labels of the secondary axis stand outside those of the primary axis.
- Larger axis text leads to fewer steps on a horizontal axis.

The generator also writes the charts of `secondary-scales.docx` and `secondary-scales.pptx`: 1-13 with columns and a line
and 14-26 with bars, with display units, logarithmic and reversed scales, also beside a deleted axis. Microsoft Word
16.118 on macOS 27.2 exported the PDF reference of the document. It shows that:

- Beside a deleted axis both groups share the bounds and the logarithmic base of the other one, but each keeps its own
  direction and display units.
- Data labels are divided by the display units of their own axis.
- The unit label has the automatic text in bold, in the text of the chart and not of its axis. It stands outside the tick
  labels at the high end of the axis, and is turned a quarter beside a vertical axis. A deleted axis has none.

Run `python3 Sources/OfficeIMO.TestAssets/Documents/Charts/SecondaryAxes/generate.py` from the repository root to
recreate the files. To refresh a reference, open the file in PowerPoint or Word and export it as PDF.

The generator, presentation and reference use the repository's [MIT license](../../../../../LICENSE).
