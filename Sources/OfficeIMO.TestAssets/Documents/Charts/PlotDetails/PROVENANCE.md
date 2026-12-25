# Chart plot details

`generate.py` writes three packages with the same 30 charts, `plot-details.pptx` (one
chart per slide), `plot-details.docx` (one chart per page) and `plot-details.xlsx` (one
chart per worksheet), with the package writer of the `AutomaticColors` fixtures.

| Charts | Content |
| --- | --- |
| 1-6 | Smoothed line and scatter series, with two and three points, uneven spacing and a line that turns back |
| 7-14 | Pie-of-pie and bar-of-pie with each split type, a stored fill for the combined slice (9) and labels (13, 14) |
| 15-17 | Up/down bars with automatic and stored fills, on stock and line charts |
| 18-21 | Drop lines and series lines |
| 22-23 | Markers without a fill or without an outline |
| 24-26 | Linear gradient fills |
| 27-28 | Inverted negative bars with an automatic and a stored fill |
| 29-30 | Filled radar and data table |

Microsoft PowerPoint 16.118.1 (16.118.26121929) on macOS 27.2.1 exported
`microsoft-powerpoint-16.118-plot-details.pdf`. Its paths show that:

- A smoothed line is a cubic Bezier through its points. Each control point lies a sixth of the
  distance between the two neighbours away from its point. At both ends it lies a third of the
  way along the straight line to the neighbour. All curves in charts 1-6 follow this to rounding.
- The gap between the two plots is the gap width times the radius of the first pie, and half
  of that for bar-of-pie. The second size is relative to the first pie. A second bar is as
  wide as the second radius and twice as high.
- The combined slice is centred on the right and the second pie starts at the angle where it
  ends. The connector lines touch the second pie as tangents. An automatic split of seven
  points moves three.
- Pie slices have no outline.
- Up/down bars without stored formatting are `F9F9F9` and `3F3F3F` with a 1 point black
  outline and cover the lines. Equal first and last values draw a flat down bar.
- Automatic drop, series, high-low and connector lines are black and 1 point wide. Automatic
  series lines are 3 points wide, as in the `AutomaticColors` exports of Word and Excel.
- A linear gradient runs from corner to corner. With `scaled="0"` the stored angle is the angle
  on the page. With `scaled="1"` it follows the proportions of the shape: 45 degrees on a
  column 0.695 times as wide as high are drawn at 34.8 degrees.
- Inverted negative bars without a stored fill are white with a 0.75 point black outline.
- A radar with a highest value of 9 has rings from 0 to 9 by 1, without headroom.

`gradient-angles.pptx` holds columns and bars with gradients of 30, 45 and 120 degrees, each
with `scaled="0"` and `scaled="1"`, and `microsoft-powerpoint-16.118-gradient-angles.pdf` is
its PowerPoint export.

Only PowerPoint and chart style 2 are covered. Word and Excel exports, other styles and inverted
patterns or gradients are not.

Run `python3 Sources/OfficeIMO.TestAssets/Documents/Charts/PlotDetails/generate.py` from the
repository root to recreate the packages. To refresh the reference, open the presentation in
PowerPoint and export it as PDF.

The generator, packages and reference use the repository's [MIT license](../../../../../LICENSE).
