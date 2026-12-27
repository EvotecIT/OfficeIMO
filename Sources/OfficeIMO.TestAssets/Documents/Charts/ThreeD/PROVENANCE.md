# 3-D charts

`generate.py` writes `three-d.pptx` with one chart per slide, using the package writer of the `AutomaticColors` fixtures.

| Charts | Content |
| --- | --- |
| 1-24 | Columns: rotation, elevation, right angles, perspective, height, depth, gaps, shapes and stacks |
| 25-31 | Columns that stand behind each other along a series axis |
| 32-47 | Bars and the remaining column shapes |
| 48-55 | Lines and areas |
| 56-66 | Pies: elevation, perspective, height and slices that are pulled out |
| 67-74 | Surfaces, wireframes and contours |
| 75-84 | Walls and floors with fills, data labels and legends |
| 85-90 | Views without angles, and data tables |

Microsoft PowerPoint 16.118 on macOS 27.2 exported the presentation. The PDF reference holds the charts 1, 2, 5, 8, 25, 26,
48, 51, 56, 60, 65, 67, 70, 71, 88 and 89 of that export. It shows that:

- A view without `rAngAx` has right angles, and missing angles are zero. A chart with only `<c:perspective/>` in its view
  therefore looks flat.
- The space is as large as the plot allows. Its depth follows from the width of a column, the number of series behind each
  other, `depthPercent` and, for columns and bars, `gapDepth`.
- The value axis has no room above the highest value, and steps of at least 1.6 times the text size.
- The sides of a solid are darker shades of its fill. The light on a surface chart stays with the viewer.
- A pie never has right angles. Its rotation turns the first slice.
- The legend of a surface chart lists the steps of the value axis with their colours.
- A data table hangs on the front edge of the floor at right angles. In perspective it stands below the category names.

Not drawn as in the export: walls and floors with a thickness are thin, and an upright front is slightly darker when
the chart faces the reader.

Run `python3 Sources/OfficeIMO.TestAssets/Documents/Charts/ThreeD/generate.py` from the repository root to recreate the
presentation. To refresh the reference, open it in PowerPoint and export it as PDF.

The generator, presentation and reference use the repository's [MIT license](../../../../../LICENSE).
