# Shadows and bevels of charts

`generate.py` writes three presentations with one chart per slide: `effects.pptx` with
shadows and other effects, `bevels.pptx` with lights and bevels, and `theme-effects.pptx`
with a theme whose three effects have different colours. Each was opened in Microsoft
PowerPoint 16.118 for Mac and exported as PDF.

The exports show that:

- The shadows of a chart group are painted below all of its shapes, so stacked columns
  do not darken each other. Every shape has its own shadow, and overlapping ones add up.
- Shadows of columns, bars, areas, lines and markers end at the plot area. Those of pie
  and doughnut slices do not. Legend keys have no shadow, but they are bevelled.
- Blurred edges follow a Gaussian whose deviation is a third of the blur radius.
- A half transparent fill shows its shadow and makes it half as strong.
- A point with its own shape properties does not take the effects of its series.
- Classic chart styles 9 to 16, 17 to 24 and 25 to 32 use the first, second and third
  effect of the theme, and 41 to 48 the third again. Styles 1 to 8 and 33 to 40 use none.
  They apply to filled series and to markers, not to lines, also when the series stores
  its own fill. An empty effect list removes the shadow of the theme, but not its bevel.
- A round bevel is a quarter of an ellipse with the stored width and height, 6 pt each
  by default. The turn of the light rotates the shading. Bevels wider than half of a
  shape meet in a ridge, and a light without a bevel only changes the colour.

The shading in `Sources/OfficeIMO.Core/OfficeChartEffects.cs` was fitted to the colours of
such exports. Resized shadows, inner shadows, glows, soft edges, the shadows of the plot
and chart area, other lights and profiles, and bevels of gradient fills stay reported.

Run `python3 Sources/OfficeIMO.TestAssets/Documents/Charts/Effects/generate.py` from the
repository root to recreate the presentations. It uses only the Python standard library
and fixed timestamps, so the bytes are reproducible.

| File | SHA-256 |
| --- | --- |
| `effects.pptx` | `e977778fa9e6ecb03747f34fd1fe3e1c7b75d7a3810e405b8207e376ab9975ee` |
| `bevels.pptx` | `2dbc9dacc7ea56853bdaa938b7a857f04401f76a08dc79102663e2c34e688489` |
| `theme-effects.pptx` | `ae9c7ee26fae0085d64520898c4965ff34c538eced97febbfa64179ef6268cf8` |
| `microsoft-powerpoint-16.118-effects.pdf` | `c3694d65acb0c43ca1e682439fdaa14ca7ec9d11ab89417239a97199540ed597` |
| `microsoft-powerpoint-16.118-bevels.pdf` | `6a0f98240ae13a1fa6d8aaa2d7be2bb99fc9e66ed01faa5f5eaa17bba1c2e079` |
| `microsoft-powerpoint-16.118-theme-effects.pdf` | `98fe6816d4d0a2bc6da794d4b76110d3614a5a26c60db795492ea9adaf8ead70` |

The generator, presentations and exports use the repository's [MIT license](../../../../../LICENSE).
