# Treemap and sunburst charts

`generate.py` writes `hierarchy-charts.pptx` with one Office 2016 chart (`cx:chartSpace`) per slide, using the package writer of the
`Waterfall` fixture and the chart style of the `AutomaticColors` fixtures.

| Slides | Content |
| --- | --- |
| 1-54 | Treemaps: one to three levels, labels of groups, banners, legends, fills and outlines, uneven levels, blank and returning names, zero, missing and negative values, long names, frame sizes, chart styles, many values, and two series |
| 55-95 | Sunburst charts with the same data and settings |

Microsoft PowerPoint 16.118 on macOS 27.2 exported the presentation as PDF, and Microsoft Word 16.118 the charts of slides
54 and 95. The exports are not stored. They show that:

- **Names**: Neighbouring rows with the same outer name form a group, and a name that returns later starts another one. A blank outer cell
  continues the group above. A row without inner names is a member of its last named level. Rows with equal names stay apart.
- **Point numbers**: Fills and labels of single points count every name, a group before its members, also those that are not drawn. A fill
  of a group counts for its members too.
- **Values**: Zero, negative and missing values are not drawn. The size of a group is the sum of its members.
- **Colours**: Each outermost name takes the next colour of the chart's colour part, in the order of the file.
- **Treemap**: The largest tile comes first, and equal ones keep the order of the file. Tiles fill a column at the left of an area at least
  as wide as high, or else a row at its top. A tile joins as long as the largest distance of width divided by height from 1 does not grow.
  Members stand at the bottom left with their names, only outermost groups have a label, at the top left or in a banner 18.72 points high, and
  groups lower than about 40 points have neither.
- **Sunburst**: The hole is as wide as two rings. Segments run clockwise from the top, the largest first and of equal ones the last of the
  file. Labels run along the radius and are left out where the inner edge of the segment is shorter than their lines are high. They are white,
  or dark over a pale fill. A label box or a missing fill does not change it, so light text can vanish on them.
- **Several series**: Every series fills the whole plot and lies over the one before it, with its own names and sizes. The labels of all
  series stand on top, and the legend has the names of the first.
- Labels of groups never show a value. The stored label positions have no effect.

Not drawn as in the export:

- A label colour from the chart style, which PowerPoint changes for sunburst charts (slide 84). The labels are white.
- Legend keys are slightly smaller than in PowerPoint, and names break at other places where a tile or ring is barely wide enough.

The export used Polish regional settings, so its numbers have decimal commas.

Run `python3 Sources/OfficeIMO.TestAssets/Documents/Charts/Hierarchy/generate.py` from the repository root to recreate the
presentation. To compare, open it in PowerPoint and export it as PDF.

The generator and presentation use the repository's [MIT license](../../../../../LICENSE).
