# Bubble chart axes

`generate.py` writes three presentations with one chart per slide, using the series and axis helpers of the
[`BubbleLabels`](../BubbleLabels/PROVENANCE.md) fixtures. `bubble-axes.pptx` holds:

| Charts | Content |
| --- | --- |
| 1-25 | Automatic axes with different bubble scales, sizes and positions, size as width, two series |
| 26-36 | Stored axis limits and major units, bubbles at and outside the limits |
| 37-41 | Gridlines and tick marks |
| 42-53 | Crossing, reversed, moved and deleted axes |
| 54-58 | Display units and logarithmic axes |
| 59-63 | Colours by point and series without a stored fill |
| 64-83 | Missing, zero, negative and text values, lists of different lengths (chart 75 repeats 73) |

`bubble-log-axes.pptx` holds logarithmic axes (1-21), inverted negative values (22-24), colours by point (25-26), legend
positions (27-29) and lists of different lengths (30-31). `bubble-sizes.pptx` holds charts of other sizes, with and
without title, legend, axes and a stored plot area.

Microsoft PowerPoint 16.118 on macOS 27.2 exported the PDF references. They show that:

- The largest bubble has the diameter `A * 3s / (3s + 1000)` at a bubble scale of `s` percent. `A` is the shorter side of
  the chart less 10.5 points, after its height is reduced by 29.5 points for a title and by 24 points for a legend above
  or below. Axes, axis titles and a stored plot area do not change it.
- Automatic axes reach past the values by the part `r / (L - 2r)` of their range, where `r` is the radius of the largest
  bubble and `L` is `A` less 11.7 points, and then on to the next step. The range counts from zero where the axis would
  start there. Bubbles without a size count too. A bubble scale of zero adds nothing.
- Bubbles centred outside stored limits are left out. Others are cut at the edge of the plot.
- An automatic logarithmic axis ends at `log(max) + |ceil(log(max))|`, not at a whole power.
- The horizontal axis has at most eleven steps and the vertical one ten. The room they need is in the notes of the
  [Excel defaults](../ExcelDefaults/PROVENANCE.md).
- Colours by point only apply to a single series without a stored fill. The legend lists its X values either way.
- A point without X, Y or size has no bubble. Without numbers for X the points are counted. The shortest list ends a
  series, but sizes left over after it still count for the largest size.
- Negative sizes are hidden, or shown in white with a black outline of 0.75 points. Only bubbles that are shown count for
  the largest size. Inverting negative values has no effect.
- Bubbles without a stored outline have none.
- Keys in the legend are round.

Not drawn that way yet:

- Three-dimensional bubbles are drawn flat with a warning, and refused in strict mode. No chart here has them.

Run `python3 Sources/OfficeIMO.TestAssets/Documents/Charts/BubbleAxes/generate.py` from the repository root to recreate the
presentations. To refresh the references, open them in PowerPoint and export them as PDF.

The generator, presentations and references use the repository's [MIT license](../../../../../LICENSE).
