# Categories, axis limits and looks that a chart leaves to Office

`generate.py` writes `axis-defaults.pptx` with 174 charts, one per slide, using the helpers of the `SourceFormats`
fixtures.

| Charts | Content |
| --- | --- |
| 1-18 | Series without categories, with too few of them or with blank names; scatter charts without X values |
| 19-66 | Automatic limits of columns, lines, areas, bars, scatter and radar charts whose values lie close together |
| 67-80 | Large and small numbers on value axes |
| 81-93, 166, 167 | Stored minimum, maximum and unit |
| 94-103, 164, 165, 173, 174 | Stacks on a logarithmic axis: 100%, negative and below 1 |
| 104-115, 168, 169 | Negative columns and bars with and without `c:invertIfNegative` |
| 116-130 | Lines and scatter charts with and without `c:smooth`; automatic trendlines |
| 131-154, 161-163, 170-172 | Outlines, line widths and markers of the chart styles |
| 155-160 | Dates below zero |

Microsoft PowerPoint 16.118 on macOS 27.2 exported the PDF reference. It shows that:

**Categories**

- Points of a chart without categories are numbered 1, 2, 3. Otherwise the names come from the first series that has them.
  Points past the end of that list, and missing or empty names, stay blank.
- Scatter points without X values, or with text as X values, stand at 1, 2, 3.

**Value axes**

- An automatic axis leaves out zero when the values lie close together, also below bars and areas.
- `General` labels use scientific notation from 1000000000 on.
- Steps are counted from a stored minimum, or else from a stored maximum: minimum 3 with unit 5 gives 3, 8, 13.
- The gridline at the low end is drawn when the other axis crosses further up.

**Logarithmic stacks**

- 100% stacks run from 10% to 100%. Bars start at the axis minimum, areas at 1.
- Negative values are not drawn. The positive value right after a leading negative one is not drawn either, but
  counts in the total.
- A bar whose own value is below 1 is white with an outline, also where the stack ends above 1.

**Series**

- Without `c:invertIfNegative` negative columns are white with a black outline of 0.75 points. A `c:dPt` answers for
  itself.
- The legend lists the points instead of the only series when a `c:dPt` stores another colour (chart 111).
- Without `c:smooth` lines and all scatter charts are smoothed. `c:scatterStyle` has no effect.
- An automatic trendline is 1 point wide in the text colour. A stored width is kept.
- Filled series have an outline of 1 point in styles 9 to 16 (white), 33 (black), 34 (their own colour, shaded by half)
  and 35 to 40 (the accent of the style, shaded by half).
- Lines are 3 points wide in styles 1 to 8, 7 points in styles 25 to 32 and 5 points in the others. Automatic markers
  are 9.1, 13, 16.9 and 13 points in the same groups, 1.3 times the 7, 10, 13 and 10 points of Excel. Markers with a
  stored size have that size in both. Style 34 was not measured.

**Dates below zero**

- Day 0 is labelled `1/0/1900` (charts 155 to 160).
- They stand before the first calendar day without a label. The value axis stays at day 0, or at the end when all
  dates lie before it.

Excel exports are not covered.

Run `python3 Sources/OfficeIMO.TestAssets/Documents/Charts/AxisDefaults/generate.py` from the repository root to
recreate the presentation. To refresh the reference, open it in PowerPoint and export it as PDF.

The generator, presentation and reference use the repository's [MIT license](../../../../../LICENSE).
