# Data labels

`generate.py` writes two presentations with one chart per slide, using the package writer of the
`AutomaticColors` fixtures.

`radial-labels.pptx`:

| Charts | Content |
| --- | --- |
| 1-19 | Pies without labels and with labels at each position, with values, long names and many small slices |
| 20-37 | A turned pie, large text, boxes, line breaks, legends, legend keys, slices pulled apart, zero values and one slice |
| 38-53 | Moved labels with and without leader lines, stored label sizes and single points with their own position |
| 54-61 | Doughnuts with one and two rings |
| 62-74 | Pie-of-pie charts |
| 75-88 | Bar-of-pie charts |
| 89-92 | Sizes and gaps of the second plot |

`label-fields.pptx`:

| Charts | Content |
| --- | --- |
| 1-6, 17, 19 | Fields for the value, names, percentage and cells, alone and beside typed text |
| 7-16, 18, 20, 51 | Text from cells in each kind of chart, with and without other parts |
| 21-27 | Typed text in several lines, colours and positions |
| 28-33 | Moved labels, with leader lines in the last one |
| 34-50, 52-56 | Single points and series with their own labels, boxes, sizes, negative values, and labels without a position |

Microsoft PowerPoint 16.118 on macOS 27.2 exported the PDF references. Its number separators follow the system's
region (`0,5`). They show that:

- A label at the outside end touches the circle, and best fit puts it inside its slice when it fits there. Labels of
  small slices beside each other move apart, and a leader line joins a label that ends up away from its slice.
- The labels of a doughnut stand in the middle of their ring.
- The labels of the small bar stand to its right at the outside end and for best fit.
- A leader line leads to a moved label unless leader lines are off. It is missing when the label
  still stands on the pie or right beside its slice.
- A field shows the value, name or cell of its point in the format of the label. A field for another cell shows the
  stored text.
- Text from cells comes first, before the series name. An empty cell keeps its place, so the separator behind it stays.
- A stored label size decides where the text wraps, and text that does not fit ends with an ellipsis.

Best fit of many small slices follows these rules in general, but single labels can stand up to 20 points elsewhere.

Run `python3 Sources/OfficeIMO.TestAssets/Documents/Charts/DataLabels/generate.py` from the repository root to recreate
the presentations. To refresh the references, open them in PowerPoint and export them as PDF.

The generator, presentations and references use the repository's [MIT license](../../../../../LICENSE).
