# Funnel, histogram, Pareto and box and whisker charts

`generate.py` writes `office-2016-charts.pptx` with one Office 2016 chart (`cx:chartSpace`) per slide, using the package
writer and chart style of the `AutomaticColors` fixtures.

| Slides | Content |
| --- | --- |
| 1-10 | Funnels: labels, gaps, legend, point fills, missing and negative values, rising values, long and missing names |
| 11-25 | Histograms: automatic bins, bin width and count, limits, closed sides, number formats, gap and legend |
| 26-31 | Pareto charts of names and of bins, with labels, repeated names, line colours and negative values |
| 32-43 | Box and whisker charts: quartile methods, mean lines, points, several series, few values, values below zero |
| 44-53 | Automatic bin widths, limits, missing values, histograms of names, and a label format of a Pareto chart |
| 54-66 | Fills and lines of the chart, and outlines from the chart style, also for a waterfall chart |
| 67-75 | Small automatic widths, point fills, labels inside columns, and a funnel of two series |
| 76-79 | Limits at the smallest and largest value, and a mean beyond the whiskers |

Microsoft PowerPoint 16.118 on macOS 27.2 exported the presentation as PDF; the export is not stored. It shows that:

- **Funnel**: The bars are centred and the largest value fills the plot. A zero, missing or negative value keeps its place
  without a bar. Labels always stand in the middle and are left out where they are wider than the bar.
- **Histogram**: The automatic bin width is 3.49 standard deviations of the sample divided by the cube root of the number of
  values, rounded to two digits and at most two decimals. It is 5 when that leaves nothing. Bins start at the smallest value,
  or at the underflow, and the last one ends at the overflow. A chart with a bin count divides the whole range. Edges use the
  number format of the values. A limit at the smallest value still leaves a bin such as `[1, 1]`, and the last bin without an
  overflow is always closed. Without bins, the values of equal names are added up.
- **Pareto**: The columns stand in falling order without negative ones. The line shows the shares on an axis from 0% to 100%,
  and the legend leaves it out. Fills of single points follow the sorted order.
- **Box and whisker**: Quartiles leave out the median, or include it when the chart says so. Whiskers reach the last values
  within one and a half times the height of the box, and the values beyond them are outliers. Without an outline of its own,
  a box has the line for data lines of the chart style in the colour of its series. Fills of single points have no effect.
  The value axis holds a shown mean beyond the whiskers. The names of the first series group the values of all series.
- The outline for data points of the chart style applies to all these charts and to waterfall charts.

PowerPoint also saved the presentation again. It writes `binSize`, `binCount` and `axisId` with a `val` attribute, as the generator
does: `val="10.0"` came back as `val="10"`.

Not drawn as in the export:

- The data labels of box and whisker charts, and funnels, histograms and Pareto charts with several series, which PowerPoint draws over each
  other. Both are reported.
- PowerPoint shows the labels of a Pareto chart without a number format as percentages, such as 6200% for 62. They are drawn as numbers.
- The plot is slightly lower than in PowerPoint, and long names are cut earlier.

The export used Polish regional settings, so its numbers have decimal commas.

Run `python3 Sources/OfficeIMO.TestAssets/Documents/Charts/Office2016/generate.py` from the repository root to recreate the
presentation. To compare, open it in PowerPoint and export it as PDF.

The generator and presentation use the repository's [MIT license](../../../../../LICENSE).
