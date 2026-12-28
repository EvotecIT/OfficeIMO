# Charts

Drawing charts from Word, Excel and PowerPoint files in images and PDF. The [image export capability matrix](../officeimo.image-export-capability-matrix.md) lists what each format draws today.

## Chart types

- **Details of 3-D charts**: Draw thick walls and floors, the title of a series axis, error bars, trendlines, drop lines and nested category names in 3-D charts. They are left out or simplified and reported today. Confirm the views and legends with Excel exports; the [3-D exports](../../Sources/OfficeIMO.TestAssets/Documents/Charts/ThreeD/PROVENANCE.md) come from PowerPoint.
- **Map charts**: Draw the map charts of Office 2016 and later, which need geographic data. They keep their data and formatting, but images and PDF leave them out with a reported reason today.
- **Nested names in new treemap and sunburst charts**: Create these charts with several levels of names. Those of existing files are drawn with all levels; new ones have one.
- **Details of Office 2016 charts**: Draw the data labels of box and whisker charts, and funnels, histograms, Pareto charts, treemaps and sunburst charts with several series, as in the [PowerPoint exports of these charts](../../Sources/OfficeIMO.TestAssets/Documents/Charts/Office2016/PROVENANCE.md). They are reported today.
- **East Asian and complex script fonts of Office 2016 charts**: use the fonts that an Office 2016 chart sets for these scripts; PowerPoint and Word keep the picture of such a chart, and other drawings report the difference today.
- **Office 2016 charts of Excel**: Compare Office 2016 charts whose cells are hidden or filtered, and waterfall, funnel and box charts with nested names, with Excel exports, and tilt long category names as in the [waterfall exports from PowerPoint](../../Sources/OfficeIMO.TestAssets/Documents/Charts/Waterfall/PROVENANCE.md). Every cell counts, and only the names with room are drawn today.
- **Radar chart size**: Measure category labels in a radar chart with a manual outer plot area, so its web has the same size as in Excel. Fixed-size label boxes reserve the room today.

## Fills and point styles

- **Chart fills**: Draw path gradients, gradient markers, picture fills, inverted patterns and gradients, and more pattern fills as Office does. They are approximated or skipped with a reported reason today.
- **Other chart effects**: Draw glows, soft edges, inner and resized shadows, shadows of the plot and chart area, bevels of gradient fills, and other bevel shapes and lights, as in the [shadows and bevels of PowerPoint](../../Sources/OfficeIMO.TestAssets/Documents/Charts/Effects/PROVENANCE.md). They are left out and reported today.
- **Marker sizes of chart styles**: Enlarge the automatic markers of line and scatter charts with chart styles 17 to 48, as in the [shadows and bevels of PowerPoint](../../Sources/OfficeIMO.TestAssets/Documents/Charts/Effects/PROVENANCE.md). They are smaller than in Office today.
- **Spheres of 3-D bubbles**: Draw the reflection at the lower edge of 3-D bubbles, shade their legend keys and bubbles with a pattern fill, and draw charts that mix flat and 3-D bubbles, as in the [PowerPoint export](../../Sources/OfficeIMO.TestAssets/Documents/Charts/DataShapes/PROVENANCE.md). Mixed charts are reported today.
- **Area point styles**: Confirm in native Office files what fill and outline of single area chart points mean, then draw them. They are reported today; the [LibreOffice reference](../../Sources/OfficeIMO.TestAssets/Documents/Charts/LibreOffice/PROVENANCE.md#area-point-paint) stores point fills but paints one series area.

## Axes, labels and automatic look

- **Labels and axis steps**: Compare radar value labels over filled series, best-fit pie labels of many small slices and charts of a small plot with more Office exports. The [data-label exports](../../Sources/OfficeIMO.TestAssets/Documents/Charts/DataLabels/PROVENANCE.md) cover ordinary sizes.
- **Text of each axis**: Draw a primary value axis whose text differs from that of the category axis, as in some [secondary-axis exports](../../Sources/OfficeIMO.TestAssets/Documents/Charts/SecondaryAxes/PROVENANCE.md). Such charts are skipped or drawn with one text style and a warning today.
- **Secondary axis scales**: Draw logarithmic and reversed secondary value axes, and display units on them. Such charts are skipped with a reported reason today.
- **Logarithmic stacks**: Confirm how Office draws line, area and 100% stacks with negative values on a logarithmic axis, then draw them. They are rejected today.
- **Day zero on date axes**: Label it 1/0/1900 as Office does. It shows as 12/31/1899 today.
- **Axis lines of new Excel charts**: Give charts added with a style preset the thin axis lines and gridlines of that style, compared with Excel. Excel draws them heavy and black today.
- **Defaults of Excel**: Compare bubble sizes and labels, legends that list points, logarithmic axes below 1 and automatic axis limits with Excel exports. They follow PowerPoint's exports today; the stored Excel exports of [automatic colors](../../Sources/OfficeIMO.TestAssets/Documents/Charts/AutomaticColors/PROVENANCE.md) and [series paint](../../Sources/OfficeIMO.TestAssets/Documents/Charts/SeriesPaint/PROVENANCE.md) cover only colours, frames and ordinary axes.
- **Fractions in Excel cells**: Compare cells and `TEXT` with formats such as `# ?/?` with Excel. They show the nearest fraction today, while chart labels follow the [fractions of PowerPoint](../../Sources/OfficeIMO.TestAssets/Documents/Charts/Fractions/PROVENANCE.md).
