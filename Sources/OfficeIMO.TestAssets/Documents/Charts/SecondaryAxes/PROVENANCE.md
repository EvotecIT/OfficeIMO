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

Charts 6, 8, 22 and 24 are not drawn yet, since the text of their primary value axis differs from that of the category
axis.

Run `python3 Sources/OfficeIMO.TestAssets/Documents/Charts/SecondaryAxes/generate.py` from the repository root to
recreate the presentation. To refresh the reference, open it in PowerPoint and export it as PDF.

The generator, presentation and reference use the repository's [MIT license](../../../../../LICENSE).
