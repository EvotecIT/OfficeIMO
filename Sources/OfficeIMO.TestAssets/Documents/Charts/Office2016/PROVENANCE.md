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
| 80-84 | Several series: labelled boxes, histograms of bins and of names, and a Pareto chart |
| 85-87 | Numbers of the labels of a box chart, and series with bin settings of their own |

Microsoft PowerPoint 16.118 on macOS 27.2 exported slides 1-79 as PDF. Microsoft Word 16.118 exported a document with the
charts of slides 39, 75 and 80-87, and 90 more box, histogram and Pareto charts. The exports are not stored. They show that:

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
  The value axis holds a shown mean beyond the whiskers and ends at least a twentieth of the distance between the lowest and the
  highest value beyond them, also when it starts at zero: values from 2 to 47.7 end at 50, and from 2 to 48 at 60. The names of the first series group the values of all series.
- **Labels of a box**: The ends of the whiskers, both quartiles, the median, a shown mean and every shown point have a label, at the right
  unless the chart says otherwise. It touches what it labels, and labels may cover each other.
- **Settings of one label of a box**: The labels of a series are numbered box by box. Each box takes a number for every value, from the
  lowest to the highest, and then for the lower quartile, the median, the upper quartile and the mean, also for what is not shown. The
  whiskers have the numbers of the lowest and the highest value that are no outliers.
- **Several series**: Funnels lie over each other, each as wide as its own largest value, with all labels on top. Histograms and Pareto
  charts stand beside each other by position: every series has bins, sums and an order of its own under the names of the first, and a bin
  that the first does not have is named by its number. Each series counts with its own bin settings, or adds up names. Each Pareto series has
  its own line, above its columns and below those of the next series. The automatic colours count the lines too.
- The outline for data points of the chart style applies to all these charts and to waterfall charts.

## Long and nested names

Microsoft Word 16.118 on macOS exported 112 more charts: waterfalls, Pareto charts, histograms and
funnels from 100 to 740 points wide and 120 to 560 points high, with 9-point names of one to six words. Excel for Microsoft 365 on
Windows exported charts with long and with nested names. The files are not stored. They show for the names below a chart:

- Names stand beside each other when the longest one fits its slot.
- Otherwise they take turns in two rows, the first one in the lower row, while the slot holds about three quarters of the longest name.
- Narrower slots tilt all names by 30 degrees, then by 60 degrees from about 0.6 of the longest name, and by 90 degrees from about 0.4.
  A tilted name ends below the middle of its column. Upright names are left out only where they would touch.
- A name ends after a word, with an ellipsis, when it is longer than its slot and than about a third of the height that the title and the
  legend leave. The same limit counts as the longest name in the rules above. A first word that is too long by itself is cut.
- The names beside a funnel get up to about a third of the chart width and are shortened in the same way.
- Of nested names, waterfall, funnel and box charts only show the innermost ones. Values without a name share one box.
- A Pareto chart adds up the values of the outermost names. Rows with an empty outer cell share one column without a name.

PowerPoint also saved the presentation again. It writes `binSize`, `binCount` and `axisId` with a `val` attribute, as the generator
does: `val="10.0"` came back as `val="10"`.

Not drawn as in the export:

- PowerPoint shows the labels of a Pareto chart without a number format as percentages, such as 6200% for 62. They are drawn as numbers.
- The plot is slightly lower than in PowerPoint.

The export used Polish regional settings, so its numbers have decimal commas.

Run `python3 Sources/OfficeIMO.TestAssets/Documents/Charts/Office2016/generate.py` from the repository root to recreate the
presentation. To compare, open it in PowerPoint and export it as PDF.

The generator and presentation use the repository's [MIT license](../../../../../LICENSE).
