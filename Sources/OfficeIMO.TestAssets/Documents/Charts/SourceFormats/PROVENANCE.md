# Automatic date axes and number formats of source cells

`generate.py` writes `source-formats.pptx` with one chart per slide, using the package writer of the
`AutomaticColors` fixtures.

| Charts | Content |
| --- | --- |
| 1-12, 44-65, 137-146 | Category axes with `c:auto` on, off or absent: dates with gaps, repeated, missing, unsorted, as text, from 1904, below zero, in months and years, with stored steps, a trendline, a data table and a stock chart |
| 13-43 | Number formats of the categories, for all points and for single points |
| 66-77 | Stored date axes with `c:auto` on, off or absent, over dates, other numbers and text |
| 78-97 | Value axes and data labels, linked, not linked and without a format |
| 98-121, 128-136 | Formats of single points, several series, stacks, combined charts, scatter and bubble charts, radar, logarithmic axis, display units and trendline label |
| 122-127, 142 | Pie labels with values, percentages and dates |
| 147-150 | Embedded workbooks whose cells have another format than the chart |

Microsoft PowerPoint 16.118 on macOS 27.2 exported the PDF reference. Its number separators follow the
system's region (`1 250,00`). It shows that:

**Date axes**

- An automatic category axis places its points by date when the categories of the first series are numbers and every one
  of them has a number format with a year, month or day. Hours, minutes and seconds alone do not count. The format
  of the axis and the categories of later series have no influence. An absent `c:auto` counts as on.
- A stored date axis follows the same rule while it is automatic. With `c:auto` off it takes any numbers.
- `c:tickLblSkip` then sets the step of labels and tick marks in days, months or years, and `c:tickMarkSkip` is ignored.
- Points without a date are left out.
- Radar charts have no date axis, but show the dates as names.

**Number formats**

- `sourceLinked="1"` and an absent `c:numFmt` both follow the cells. The code stored beside `sourceLinked="1"` is ignored,
  also when the cache has no format, which counts as `General`.
- A value axis takes the format of the first point of its first series, in the order of the file. An axis of 100% stacks
  shows `0%`.
- Each data label, category name and data table cell takes the format of its own point. Category names in labels
  follow the category cells, and X values the X cells.
- Percentages in labels are `0%` unless the label has its own code. Beside a value, that code applies to the
  percentage and the value keeps the format of its cell.
- Labels are divided by the display unit of their axis.
- `General` labels of 100000000000 and more use scientific notation with up to five decimals.
- A missing point that is drawn as zero is labelled `0`, whatever the format of the other points.
- Only the formats in the chart count, not those of an embedded workbook.

Not drawn that way yet:

- Dates below zero get slots before the first calendar day (chart 55). They are placed side by side with a warning.
- The value axis of columns whose values lie close together starts near the lowest value instead of at zero
  (charts 91 and 132).
- `# ?/?` finds a nearer fraction than PowerPoint in one label (chart 95).
- Bubble charts with data labels are refused (chart 118).

Excel exports are not covered.

Run `python3 Sources/OfficeIMO.TestAssets/Documents/Charts/SourceFormats/generate.py` from the repository root to
recreate the presentation. To refresh the reference, open it in PowerPoint and export it as PDF.

The generator, presentation and reference use the repository's [MIT license](../../../../../LICENSE).
