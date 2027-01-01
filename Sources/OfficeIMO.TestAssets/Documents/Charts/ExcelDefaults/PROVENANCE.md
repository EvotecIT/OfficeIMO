# Chart defaults of Excel

`generate.py` writes two workbooks with the chart parts of the other fixtures. `excel-defaults.xlsx` has 87 charts that leave
bubble sizes, axis limits and steps, legends of points and the size of radar charts to Excel. `excel-2016-charts.xlsx` has
19 Office 2016 charts, whose cells are partly hidden or filtered out. With a folder as argument the script also writes
charts with long and nested names and with the fills of the `Fills` fixture.

`excel-axes.csv` lists the limits and the major unit that Excel reports for the axes of the first workbook. Excel for
Microsoft 365 on Windows opened both files without a repair and saved them as PDF on 31 December 2026. The text and path
positions of the PDF, together with the PowerPoint and Word exports beside the other fixtures, show that:

**Steps of a value axis**

- The step is the smallest 1, 2 or 5 times a power of ten with at most ten intervals (eleven across a bubble chart) that have
  room in the plot. Measured in font sizes, `n` intervals need `1.08 n + 2` in height and `3.4 n + 1.55` in width. A stored
  inner plot area needs only `1.08 n`.
- The step is chosen before nested names or a data table take their room.
- Small charts have the same rules, so an axis may have a single interval.

**Points with their own colours**

- A line, also in a radar or scatter chart, has the colour of the point it leads to, and each point has the automatic marker of
  its number. The last side of a radar chart has the colour of the first point.
- The legend lists the points with their markers. A point without a name keeps an empty entry, and points of scatter and
  bubble charts are listed by their X value.
- Entries that fit into one row are as wide as their own names.

**Radar charts**

- Names stand beside the ends of the spokes. The web takes what the longest name leaves in width and one line of text at the
  top and bottom leave in height.
- With a stored plot area names wrap at a quarter of the width of an outer area and a fifth of an inner one.
- Long names end with an ellipsis. They may be 0.4 times as high as the place of the web, or half as high as an inner area. The web
  leaves room for the lines that the longest name needs in a third of the width, or for one line when they would take more than a
  quarter of the height. 220 radar charts exported with Word 16.118 on macOS, which are not stored, have the same names.
- `n` intervals need `1.6 n - 3.45` font sizes of the radius.

**Hidden cells**

- Office 2016 charts leave hidden rows out before they count, sort or group anything. Totals keep their place in the list, so
  a total after a hidden row belongs to the next point.
- Without a visible name column the points are numbered.

Not drawn as in the export: one scatter axis has a step of 0.5 instead of 1 in a PDF, where its plot is two points wider. Word and
Excel give up a stored inner area when the names of a radar chart need more room than the chart has beside it; it is kept here.

The generator and workbooks use the repository's [MIT license](../../../../../LICENSE).
