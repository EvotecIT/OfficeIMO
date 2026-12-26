# Charts

Drawing charts from Word, Excel and PowerPoint files in images and PDF. The [image export capability matrix](../officeimo.image-export-capability-matrix.md) lists what each format draws today.

## Chart types

- **3-D charts and surfaces**: Draw true 3-D depth and perspective, and surface bands with their color scale. These charts are flattened and reported as `chart-flattened` today.
- **Radar chart size**: Measure category labels in a radar chart with a manual outer plot area, so its web has the same size as in Excel. Fixed-size label boxes reserve the room today.

## Fills and point styles

- **Chart fills**: Draw path gradients, gradient markers, picture fills, inverted patterns and gradients, and more pattern fills as Office does. They are approximated or skipped with a reported reason today.
- **Area point styles**: Confirm in native Office files what fill and outline of single area chart points mean, then draw them. They are reported today; the [LibreOffice reference](../../Sources/OfficeIMO.TestAssets/Documents/Charts/LibreOffice/PROVENANCE.md#area-point-paint) stores point fills but paints one series area.

## Axes, labels and automatic look

- **Labels and axis steps**: Place pie labels where Office does, also beside the bar of a bar-of-pie chart, and draw radar value labels over filled series. Compare with the [automatic-color](../../Sources/OfficeIMO.TestAssets/Documents/Charts/AutomaticColors/PROVENANCE.md) and [plot-detail](../../Sources/OfficeIMO.TestAssets/Documents/Charts/PlotDetails/PROVENANCE.md) exports, and add Office exports of small plots.
- **Logarithmic stacks**: Confirm how Office draws line, area and 100% stacks with negative values on a logarithmic axis, then draw them. They are rejected today. Bars below 1 should be white with an outline, as in charts 100 and 101 of the [axis-default fixtures](../../Sources/OfficeIMO.TestAssets/Documents/Charts/AxisDefaults/PROVENANCE.md).
- **Day zero on date axes**: Label it 1/0/1900 as Office does. It shows as 12/31/1899 today.
- **Axis lines of new Excel charts**: Give charts added with a style preset the thin axis lines and gridlines of that style, compared with Excel. Excel draws them heavy and black today.
- **Point formatting beside hidden rows in Excel**: Keep the colours, inverted bars and slice offsets of single points on their points when a chart leaves out hidden rows, as Word and PowerPoint charts do.
- **Line of the secondary value axis**: Draw a secondary value axis with its own line and tick mark formatting. It follows the primary value axis today, so it has no line when that one has none.
