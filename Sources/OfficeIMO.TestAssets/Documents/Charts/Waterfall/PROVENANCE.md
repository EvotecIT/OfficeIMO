# Waterfall charts

`generate.py` writes `waterfall.pptx` with one Office 2016 waterfall chart (`cx:chartSpace`) per slide, using the package
writer and chart style of the `AutomaticColors` fixtures.

| Slides | Content |
| --- | --- |
| 1-4 | Totals, no totals, no layout properties, and values that cross zero |
| 5-7 | Connector lines off and on, no gap, and totals that differ from the running sum |
| 8-10 | Fills and lines of the series and of single columns |
| 11-17 | Data labels: positions, text, number formats, hidden labels, names and separators |
| 18-21 | Number format of the cells, axis limits, titles, lines and a hidden value axis |
| 22-26 | Large and small values, falling values, missing values and names, and long names |
| 27-29 | Two series, fills of the plot and chart area, and text colours from the chart style |

Microsoft PowerPoint 16.118 on macOS 27.2 exported the presentation as PDF; the export is not stored. It shows that:

- The legend always lists "Increase", "Decrease" and "Total" in the first three accent colours. A fill of the series
  colours all columns and keys, and the fill of a column only that column.
- A total stands on zero and is as high as its own value. The next change goes on from there, also when the value differs
  from the running sum.
- Connector lines have the line of the series, or else the series line of the chart style, and lead from the end of a column to the start of the
  next. They are drawn unless `connectorLines` turns them off. They lead across a missing value.
- The value axis always holds zero, and its limits are those of a column chart. Category names stand below the plot.
- Labels at the outer end stand above increases and below decreases. Labels inside a column are white.
- A change of zero is a thin line in the colour of an increase.
- Two series are drawn over each other, each with a running sum of its own.
- Text and lines that the chart leaves out come from its chart style part.

Long category names follow the [rules measured for all Office 2016 charts](../Office2016/PROVENANCE.md#long-and-nested-names).

The export used Polish regional settings, so its numbers have decimal commas. PowerPoint does not open such a chart without
its workbook, style and colour parts. Excel stores the cells behind hidden names (`_xlchart.v1.N`) and no copy of the values;
that form is covered by a test that writes it.

Run `python3 Sources/OfficeIMO.TestAssets/Documents/Charts/Waterfall/generate.py` from the repository root to recreate the
presentation. To compare, open it in PowerPoint and export it as PDF.

The generator and presentation use the repository's [MIT license](../../../../../LICENSE).
