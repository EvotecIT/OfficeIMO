# Uneven data, date steps and spheres

`generate.py` writes `data-shapes.pptx` with one chart per slide, using the package writer of the `AutomaticColors` fixtures.

| Charts | Content |
| --- | --- |
| 1-6 | Series and category names with different numbers of points |
| 7-14 | A date axis with major and minor steps, some of them missing or smaller than a day |
| 15-20 | Flat bubbles, and bubbles with `bubble3D` in several colours |

Microsoft PowerPoint 16.118 on macOS 27.2 exported the presentation to the PDF reference. It shows that:

- An axis is as long as the longest list of values. Further names have no place on it, and values without a name stay unnamed.
- The names come from the first series that has some, also when a later series has more of them.
- Without a minor step of at least one day the minor marks are one unit of the major step apart: a day for a step of seven days,
  a month for a step of a month.
- Bubbles with `bubble3D` have the size of flat ones and are shaded as spheres, lit from the upper left.

Not drawn as in the export: the reflection at the lower left of a sphere, and the shaded spheres in the legend.
