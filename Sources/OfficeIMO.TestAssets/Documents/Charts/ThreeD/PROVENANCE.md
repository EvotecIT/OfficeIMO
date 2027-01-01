# 3-D charts

`generate.py` writes `three-d.pptx` with one chart per slide, using the package writer of the `AutomaticColors` fixtures.

| Charts | Content |
| --- | --- |
| 1-24 | Columns: rotation, elevation, right angles, perspective, height, depth, gaps, shapes and stacks |
| 25-31 | Columns that stand behind each other along a series axis |
| 32-45 | Bars and the remaining column shapes |
| 46-55 | Lines and areas |
| 56-66 | Pies: elevation, perspective, height and slices that are pulled out |
| 67-74 | Surfaces, wireframes and contours |
| 75-84 | Walls and floors with fills, data labels and legends |
| 85-90 | Views without angles, and data tables |
| 91-102 | Axes that cross elsewhere, reversed names, stored ends of the axes, stacked lines and dates |
| 103-104 | Two flat charts that follow the same rules |

Microsoft PowerPoint 16.118 on macOS 27.2 exported the presentation. The PDF reference holds the charts 1, 2, 5, 8, 25, 26,
48, 51, 56, 60, 65, 67, 70, 71, 88, 89 and 91 to 104 of that export. It shows that:

- A view without `rAngAx` has right angles, and missing angles are zero. A chart with only `<c:perspective/>` in its view
  therefore looks flat.
- The space is as large as the plot allows. Its depth follows from the width of a column, the number of series behind each
  other, `depthPercent` and, for columns and bars, `gapDepth`.
- The value axis has no room above the highest value, and steps of at least 1.47 times the text size.
- The sides of a solid are darker shades of its fill. The light on a surface chart stays with the viewer.
- A pie never has right angles. Its rotation turns the first slice.
- The legend of a surface chart lists the steps of the value axis with their colours, the highest first beside the chart and the
  lowest first above or below it.
- A data table hangs on the front edge of the floor at right angles. In perspective it stands below the category names.
- The value axis of bars moves with its crossing: to the top of the back wall, or in front of the bars. High and low labels
  count from the first category, so they change sides when the names are reversed.
- Areas begin where the category axis crosses, and so does the lowest area of a stack.
- Lines and areas are cut at a stored end of an axis. The points of a surface are moved onto it instead, and a flat top has
  the colour that follows the last band.
- A band without a fill is left open. A surface chart ignores that its categories are dates.
- The depth follows from the number of points, also on a date axis.

Further exports of Word, Excel and PowerPoint for macOS and Windows, which are not stored here, agree with each other on these details:

- Walls and the floor grow outwards by their thickness, a percentage of the height of the chart, each on its own. Bars swap the
  floor and the side wall. Grid lines cross the edges of the walls.
- The title of the series axis stands beside the names of the series in lines of at most about a fifth of the width of the chart,
  or below the names when they run across the page.
- The levels of nested names follow the front edge of the floor, with separators between the groups, or the line where the axis
  crosses. High names stand above the back wall, or beside it for bars.
- The separators replace the tick marks of the axis. Names that stand away from the axis leave its tick marks in place. An edge
  that runs steeply away from the reader has neither nested names nor tick marks.
- Drop lines stand at the front of each line or area and end at the category axis, also below it.
- Error bars and trendlines are not drawn, but the equation and the legend entry of a trendline are.

Not drawn as in the export: an upright front is slightly darker when the chart faces the reader.

Run `python3 Sources/OfficeIMO.TestAssets/Documents/Charts/ThreeD/generate.py` from the repository root to recreate the
presentation. To refresh the reference, open it in PowerPoint and export it as PDF.

The generator, presentation and reference use the repository's [MIT license](../../../../../LICENSE).
