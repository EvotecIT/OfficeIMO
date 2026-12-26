# Text shaping

Turning text into correctly placed glyphs for complex scripts, mixed directions and vertical writing. The [multilingual shaping guide](../officeimo.core-guide.md#managed-multilingual-shaping) covers .NET, and the [JavaScript README](../../Sources/OfficeIMO.JavaScript/README.md#optional-multilingual-pdf-shaping) covers the browser package and its optional HarfBuzz and bidi providers.

## Managed shaping in .NET

- **Contextual font rules**: Give nested contextual lookups that match further glyphs their own lookup flags when these differ from the calling lookup, and honor lookup flags for default Latin ligatures in text without marks. Fonts that need either are declined today.
- **More complex scripts**: Shape Tai Tham, Javanese, Balinese and other scripts of the Universal Shaping Engine, and Tibetan, on every platform, including iOS, Android and NativeAOT, without the optional HarfBuzz package.
- **Vertical text**: Place vertical glyphs in Drawing and PDF with vertical substitutions (`vert`, `vrt2`) and vertical metrics, without the HarfBuzz package.
- **Script-by-script checks**: Compare each script with HarfBuzz glyphs, clusters and positions over documented fonts and texts, and accept it in managed shaping only when the results match.

## Shaping in JavaScript

- **Direction and line breaks**: Build direction, paired brackets, mirroring, grapheme and line boundaries on one Unicode version. Pass the Unicode [bidi](https://www.unicode.org/reports/tr9/), [segmentation](https://www.unicode.org/reports/tr29/) and [line-breaking](https://www.unicode.org/reports/tr14/) test files, including wrapped mixed-direction paragraphs, and reject unsupported boundaries explicitly.
- **Latin shaping**: Add common ligatures and kerning for named static TrueType fonts with the same feature behavior as .NET, and report unsupported lookups. Compare glyphs, positions and clusters with independent shaping, and check wrapping, search and subsetting.
- **Arabic shaping**: Add joining, required ligatures, contextual forms and mark placement together with line reordering. Compare text with diacritics, lam-alef, digits and Latin fragments with reference shaping and rendering, and keep extracted text and link boundaries intact.
- **Further scripts**: Add complex scripts one script and font profile at a time, with reference texts, damaged-font tests and independent rendering checks. Keep rejecting unchecked scripts, variable and color fonts, vertical text and dictionary line breaks until each has its own support.
- **Replacing the optional providers**: Switch from the HarfBuzz and bidi providers one supported profile at a time, and keep them usable until the owned engine matches them.
