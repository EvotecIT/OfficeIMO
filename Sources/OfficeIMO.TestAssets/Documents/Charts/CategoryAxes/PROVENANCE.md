# Chart category axes

`generate.py` writes three packages with the same 116 charts, `category-axes.pptx` (one chart
per slide), `category-axes.docx` (one chart per page) and `category-axes.xlsx` (one chart per
worksheet), with the package writer of the `AutomaticColors` fixtures. Labels are 10 points.

| Charts | Content |
| --- | --- |
| 1-14, 57-73 | Date axes with even, uneven, unsorted, repeated and missing dates, stored and automatic units, on columns, bars, lines and areas |
| 15-22, 106-108 | Two and three category levels, on columns, bars, lines and a reversed axis, with and without `noMultiLvlLbl` |
| 23-36, 109-116 | Data tables with each border and key setting, below clustered, stacked, percent, bar, line and combined charts |
| 37-56 | Automatic up/down bars in 20 chart styles |
| 74-105 | Date axes with 24 to 3000 days, 30 to 600 months and 24 to 120 years |

Microsoft PowerPoint and Word 16.118.1 (16.118.26121929) on macOS 27.2.1 exported the two PDF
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

Excel exports and date axes with limits are not covered.

Run `python3 Sources/OfficeIMO.TestAssets/Documents/Charts/CategoryAxes/generate.py` from the
repository root to recreate the packages. To refresh the references, open the presentation in
PowerPoint and the document in Word and export them as PDF.

The generator, packages and references use the repository's [MIT license](../../../../../LICENSE).
