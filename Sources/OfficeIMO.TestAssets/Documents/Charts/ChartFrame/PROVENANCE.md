# Chart titles, lines, legends and logarithmic axes

`generate.py` writes `chart-frame.pptx` with 109 charts, one per slide, using the package writer of the
`AutomaticColors` fixtures. Except where a chart is about it, the charts store no colours, line widths or text sizes.

| Charts | Content |
| --- | --- |
| 1-13 | Typed, long, automatic and formatted titles with several chart text settings |
| 14-29 | Lines and surfaces of 16 chart styles from 1 to 48 |
| 30-31 | Category gridlines and radar lines |
| 32-55 | Legends of bars, columns, lines, areas, scatter and combined charts, with reversed axes and trendlines |
| 56-74 | Logarithmic columns, bars, lines and scatter charts, above and below 1, with stored limits and other bases |
| 75-82, 98-102 | Titles with paragraph defaults, from the only series and from a cell |
| 83-97 | Negative columns and bars, crossings, absent `c:smooth`, and more logarithmic limits |
| 103-109 | Data labels, lines with a colour only, points in different colours and further legends |

Microsoft PowerPoint 16.118.1 on macOS 27.2.1 exported the PDF reference. Its paths and text positions show that:

**Titles and text**

- A title typed into the chart is 18-point regular Arial in the text colour, whatever the chart text is, when its
  paragraph has no `a:defRPr`. List defaults and run properties apply on top.
- With `a:defRPr`, from the only series or from a cell, a title is bold and follows the chart text. It is 10 points, or
  1.2 times a stored chart text size. Axis titles use the stored size itself.
- A title wider than 80% of the chart continues on another line.
- Other text is 10 points in the text colour, or in the background colour in styles 41 to 48.

**Lines and surfaces**

- Axis lines and major gridlines are 1 point wide in the text colour. Minor gridlines are `BCBCBC`, or `595959` in
  styles 41 to 48. Without a stored unit four of them divide each major step.
- Category gridlines stand at the tick marks, both ends included, and minor ones halfway between.
- Styles 1 to 32 have no fill or frame. Styles 33 to 40 have a white chart with a frame in `898989` and a plot in
  `E7E7E7` or an accent colour. Styles 41 to 48 have a black chart and a plot in `3F3F3F`. Word and Excel fill and
  frame the first styles too, as the `AutomaticColors` references show.
- Style 41 starts with `F9F9F9`; style 1 starts with a dark grey.

**Legends**

- Clustered bars list the last series first, unless the category axis is reversed. Stacked columns, lines and areas do
  so when the legend stands beside the plot. Each chart group is ordered on its own and trendlines follow all series.
- A key is 0.55 times the text size. When one series is a line, all keys are 1.92 times the text size wide, and lines
  show their marker.

**Logarithmic axes**

- Automatic limits always include 1. Labels stand at each power counted from the minimum, so a stored maximum between
  two powers has none.
- Where the axes cross automatically at the end of the plot, the labels stay on the low side, inside the plot.

Not drawn that way yet: negative columns without `c:invertIfNegative` are white with an outline, lines without
`c:smooth` are smoothed, automatic trendlines are black, styles 33 to 40 outline their series, and the
vertical axis of a logarithmic scatter chart below 1 stands left of the end of the plot (charts 74, 93 and 94).

New Word and Excel exports are not covered.

Run `python3 Sources/OfficeIMO.TestAssets/Documents/Charts/ChartFrame/generate.py` from the repository root to
recreate the presentation. To refresh the reference, open it in PowerPoint and export it as PDF.

The generator, presentation and reference use the repository's [MIT license](../../../../../LICENSE).
