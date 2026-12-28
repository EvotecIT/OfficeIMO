# Charts on a dark slide master

`generate.py` writes `dark-master.pptx` with seven charts. The master swaps the text and
background colours of the theme, as dark designs do, and the theme has four colours that are
easy to tell apart. The presentation was opened in Microsoft PowerPoint 16.118 for Mac and
exported as PDF. The export is not stored here; the colours in `PowerPointChartColorMapTests`
were read from it.

The export shows that:

- Text and background colours of points, series, outlines, gradients, markers, lines, slices and
  labels follow the colour map of the slide.
- A chart with a colour map of its own uses that one.
- A chart title typed without any formatting is black on every slide.
- Text of a slide without a stored colour has the text colour of the slide.

Run `python3 Sources/OfficeIMO.TestAssets/Documents/Charts/DarkMaster/generate.py` from the
repository root to recreate the presentation. It uses only the Python standard library and
fixed timestamps, so the bytes are reproducible.

| File | SHA-256 |
| --- | --- |
| `dark-master.pptx` | `5b1fd20f4b08cd82d4dc825efe71ae65416059205c0be058f995a27f2170b75f` |

The generator and presentation use the repository's [MIT license](../../../../../LICENSE).
