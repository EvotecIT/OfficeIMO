# Chart category axes

`generate.py` writes three packages with the same 116 charts, `category-axes.pptx` (one chart
per slide), `category-axes.docx` (one chart per page) and `category-axes.xlsx` (one chart per
worksheet), with the package writer of the `AutomaticColors` fixtures. Labels are 10 points.
It also writes `axis-limits.pptx`, whose 60 charts are listed further below.

| Charts | Content |
| --- | --- |
| 1-14, 57-73 | Date axes with even, uneven, unsorted, repeated and missing dates, stored and automatic units, on columns, bars, lines and areas |
| 15-22, 106-108 | Two and three category levels, on columns, bars, lines and a reversed axis, with and without `noMultiLvlLbl` |
| 23-36, 109-116 | Data tables with each border and key setting, below clustered, stacked, percent, bar, line and combined charts |
| 37-56 | Automatic up/down bars in 20 chart styles |
| 74-105 | Date axes with 24 to 3000 days, 30 to 600 months and 24 to 120 years |

Microsoft PowerPoint and Word 16.118.1 (16.118.26121929) on macOS 27.2.1 exported the PDF
references. Their paths and text positions show that:

**Date axes**

- The axis has one slot per day, month or year from the first date to the last. Points are
  drawn in date order in the middle of their slot, bars are sized by the slot, and points
  with the same date share it.
- Without a stored base unit the smallest distance between two dates decides: below 28 days
  the unit is a day, from 28 days a month and from 365 days a year.
- Labels start at the first date. Without a stored step, months and years use the smallest
  whole step that leaves 1.2 lines of text between labels. Days use 1, 2 or 7 days, 1 or 2 months,
  or whole years.
- Labels that do not fit on one line wrap at spaces, then turn by 45 degrees and then by 90.

**Category levels**

- Each level is a row 7 points higher than its text, separated where its groups change by
  lines in the colour of the axis. The names nearest to the axis are separated at every category
  when the axis has tick marks.
- Horizontal bars turn the outer names upwards.
- With `noMultiLvlLbl` the outer names follow the first category of their group on lines of
  their own.

**Data tables**

- Borders are 1 point wide in `898989`. The row of categories is 3.1 points and a series row
  3.4 points higher than its text.
- The table replaces the axis labels, except below horizontal bars and date axes, where it
  stands on its own with a row of categories.
- Stacked columns and clustered bars list their series in reverse.

**Up/down bars**

- Chart styles 1 to 48 repeat in columns of eight: greys, then the six accents mixed with
  white for up bars and black for down bars. Styles 33 to 40 have white up bars, and styles 17 to
  32 and 41 to 48 have no outline.

**`axis-limits.pptx`**

| Charts | Content |
| --- | --- |
| 1-13 | Date axes with a stored minimum or maximum |
| 14-24 | Trendlines and forecasts by date |
| 25-27 | Inverted bars without a fill |
| 28-31 | Several line groups with their own up/down bars, high-low lines and drop lines |
| 32-33 | Series lines beyond the limits of the value axis |
| 34-36 | Nested categories beside bars, drawn as one name or on the tick marks |
| 37-41 | Minor gridlines of date axes |
| 42-43 | Trendlines through dates inside months and years |
| 44-45 | Outlined areas, whole and cut at stored limits |
| 46-48 | Data tables of a logarithmic axis, with turned text and with a list style |
| 49-53 | Dates that count from 1904: months, limits, a data table, an ordinary axis and a crossing date |
| 54-55 | Nested categories drawn as one beside bars, with more names than fit and with an empty first name |
| 56 | Dates that count from 1904 as values, in labels and in a data table |
| 57-59 | Nested categories with labels on the far side of the plot |
| 60 | A smoothed line through uneven dates |

- Stored limits set the first and last slot. Lines and areas run on to the points beyond them
  and are cut at the edge of the plot. The value axis and the data table still count every point.
- Trendlines are fitted to the serial dates, or to the start of each month or year on axes with
  such units. Forecasts count in units of the axis and lengthen
  it, except beyond a stored limit. Equations use the stored numbers, also when dates count from 1904.
- Names drawn as one beside bars continue on the lines that fit the slot; the last one ends with an ellipsis
  when more follow. A name left out for lack of room takes the names of its groups with it, an empty one does not.
- Minor gridlines need a stored minor unit. Without one they fall on the label steps.
- An area has no outline where a stored limit cuts it.
- The table shows values that a logarithmic axis cannot plot. Its text ignores a list style. Turned text
  is refused by strict rendering.
- Bars without a fill stay transparent when they are inverted, even with a stored colour.
- Up/down bars, high-low lines and drop lines belong to the series of their own line group.
- Series lines keep their slope and are cut at the edge of the plot.
- Labels on the far side take all levels with them. Joined names then end on the line of the other labels.
- A date axis without stored limits is lengthened by the whole steps that a smoothed line runs past its points.
- Value axes and data labels with a source-linked format show the format of the values (chart 56), and an ordinary
  category axis with `c:auto` becomes a date axis when its numbers have a date format (chart 52). The
  `SourceFormats` fixtures cover both.
- With a stored minimum the value axis counts its steps from that minimum, which is not
  drawn that way yet.

Excel exports are not covered. The cells of the dates in `category-axes.xlsx` have the short date format.

Run `python3 Sources/OfficeIMO.TestAssets/Documents/Charts/CategoryAxes/generate.py` from the
repository root to recreate the packages. To refresh the references, open the presentations in
PowerPoint and the document in Word and export them as PDF.

The generator, packages and references use the repository's [MIT license](../../../../../LICENSE).
