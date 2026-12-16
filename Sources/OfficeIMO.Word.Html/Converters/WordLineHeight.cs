namespace OfficeIMO.Word.Html {
    /// <summary>
    /// Word's single line spacing is the font's own line height, not 1em. These ratios are that height
    /// as a fraction of the font size, measured from each face's Windows ascent and descent plus any
    /// extra line gap, which is what Word lays out with.
    /// </summary>
    internal static class WordLineHeight {
        /// <summary>The ratio for a face that isn't listed, as the Word to PDF converter assumes.</summary>
        internal const double DefaultSingleLineRatio = 1.15D;

        private static readonly Dictionary<string, double> SingleLineRatios = new(StringComparer.OrdinalIgnoreCase) {
            ["Aptos"] = 1.2847D,
            ["Aptos Display"] = 1.2847D,
            ["Calibri"] = 1.2207D,
            ["Calibri Light"] = 1.2207D,
            ["Carlito"] = 1.2207D,
            ["Cambria"] = 1.1724D,
            ["Caladea"] = 1.1724D,
            ["Arial"] = 1.1499D,
            ["Arimo"] = 1.1499D,
            ["Liberation Sans"] = 1.1499D,
            ["Arial Narrow"] = 1.1475D,
            ["Times New Roman"] = 1.1499D,
            ["Tinos"] = 1.1499D,
            ["Liberation Serif"] = 1.1499D,
            ["Courier New"] = 1.1328D,
            ["Cousine"] = 1.1328D,
            ["Liberation Mono"] = 1.1328D,
            ["Georgia"] = 1.1362D,
            ["Verdana"] = 1.2153D,
            ["Tahoma"] = 1.2070D,
            ["Trebuchet MS"] = 1.1611D,
            ["Segoe UI"] = 1.3301D,
            ["Consolas"] = 1.1709D,
            ["Garamond"] = 1.1250D,
            ["Book Antiqua"] = 1.2427D,
            ["Palatino Linotype"] = 1.3491D,
            ["Century Gothic"] = 1.2261D,
            ["Candara"] = 1.2207D,
            ["Constantia"] = 1.2207D,
            ["Corbel"] = 1.2207D,
            ["Franklin Gothic Book"] = 1.1338D,
            ["Lucida Console"] = 1.0000D,
            ["Comic Sans MS"] = 1.3936D,
            ["Impact"] = 1.2197D
        };

        /// <summary>The height of one single-spaced line of <paramref name="fontFamily"/>, in multiples of its size.</summary>
        internal static double GetSingleLineRatio(string? fontFamily) {
            if (fontFamily == null) return DefaultSingleLineRatio;
            // A CSS family list names its first choice first, possibly quoted.
            string first = fontFamily.Split(',')[0].Trim().Trim('\'', '"').Trim();
            return SingleLineRatios.TryGetValue(first, out double ratio) ? ratio : DefaultSingleLineRatio;
        }

        /// <summary>
        /// The single line height of the paragraph's tallest font, as Word sizes a line from its tallest characters,
        /// or of the paragraph mark's font when the paragraph has no runs. With an <paramref name="exportFont"/>, text
        /// is measured in the font it is exported in: its own direct font, otherwise that one.
        /// </summary>
        internal static double GetParagraphSingleLineRatio(WordParagraph paragraph, string? exportFont = null) {
            double? tallest = null;
            // Only the font is resolved: every paragraph is measured, so the rest of the formatting would cost for nothing.
            foreach (WordParagraph run in paragraph.GetRuns()) {
                double ratio = GetSingleLineRatio(ExportedFont(run, exportFont));
                if (tallest is not { } current || ratio > current) tallest = ratio;
            }
            return tallest ?? GetSingleLineRatio(exportFont ?? WordEffectiveFormatting.ResolveFontFamily(paragraph));
        }

        private static string? ExportedFont(WordParagraph run, string? exportFont) {
            if (exportFont == null) {
                return WordEffectiveFormatting.ResolveFontFamily(run);
            }
            return run.FontFamily ?? exportFont;
        }

        /// <summary>The CSS <c>line-height</c> number for Word's <paramref name="multiple"/> line spacing in a line of <paramref name="singleLineRatio"/>.</summary>
        internal static double ToCssLineHeight(double multiple, double singleLineRatio) =>
            Math.Round(multiple * singleLineRatio, 4, MidpointRounding.AwayFromZero);
    }
}
