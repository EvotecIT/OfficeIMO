# Charts

Drawing charts from Word, Excel and PowerPoint files in images and PDF. The [image export capability matrix](../officeimo.image-export-capability-matrix.md) lists what each format draws today.

## Chart types

- **3-D charts and surfaces**: Draw true 3-D depth and perspective, and surface bands with their color scale. These charts are flattened and reported as `chart-flattened` today.
- **Bubble charts**: Widen axis scales for the bubble size, draw bubbles as large as Office does and show negative sizes when requested, compared with the [series-paint fixtures](../../Sources/OfficeIMO.TestAssets/Documents/Charts/SeriesPaint).
- **Bubble chart axes**: Draw bubble charts with stored axis limits, gridlines of the X axis, automatic gridline colours, display units or colours by point, and series with missing or negative sizes, compared with the [bubble label fixtures](../../Sources/OfficeIMO.TestAssets/Documents/Charts/BubbleLabels). They are refused today.
- **Radar chart size**: Measure category labels in a radar chart with a manual outer plot area, so its web has the same size as in Excel. Fixed-size label boxes reserve the room today.

## Fills and point styles

- **Chart fills**: Draw path gradients, gradient markers, picture fills, inverted patterns and gradients, and more pattern fills as Office does. They are approximated or skipped with a reported reason today.
- **Area point styles**: Confirm in native Office files what fill and outline of single area chart points mean, then draw them. They are reported today; the [LibreOffice reference](../../Sources/OfficeIMO.TestAssets/Documents/Charts/LibreOffice/PROVENANCE.md#area-point-paint) stores point fills but paints one series area.

## Axes, labels and automatic look

- **Labels and axis steps**: Place pie labels where Office does, also beside the bar of a bar-of-pie chart, draw radar value labels over filled series, and count value axis steps from the stored minimum. Compare with the [automatic-color](../../Sources/OfficeIMO.TestAssets/Documents/Charts/AutomaticColors/PROVENANCE.md) and [plot-detail](../../Sources/OfficeIMO.TestAssets/Documents/Charts/PlotDetails/PROVENANCE.md) exports, and add Office exports of small plots.
- **Remaining automatic appearance**: Match Office's white negative columns, smoothed lines without a stored setting, black trendlines and the series outlines of the classic styles, compared with Office exports.
- **Automatic value axes**: Start the axis near the lowest value where Office does, as for columns whose values lie close together. It starts at zero today. Compare with charts 91 and 132 of the [source-format fixtures](../../Sources/OfficeIMO.TestAssets/Documents/Charts/SourceFormats/PROVENANCE.md).
- **Large numbers on value axes**: Write General axis labels from 1000000000 on in scientific notation, as Office does. They are written in full up to 100000000000 today.
- **Dates below zero**: Give them their place before the first calendar day on a date axis, as in chart 55 of the source-format fixtures. They are placed side by side with a warning today.
- **Logarithmic axes**: Confirm how Office draws 100% stacks, stacks with negative values or totals below 1, and bubble series on a logarithmic axis, then draw them. They are rejected today.
