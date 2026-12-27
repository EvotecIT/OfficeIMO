
namespace OfficeIMO.Word.Pdf {

    public static partial class WordPdfConverterExtensions {
        private static bool HasNativeTextSpacing(NativeTextSpacing spacing) =>
            (spacing.WidthPercentage ?? 100D) != 100D || (spacing.CharacterSpacing ?? 0D) != 0D ||
            spacing.KerningMinimumFontSize.HasValue || spacing.LigatureSetting != null || (spacing.Position ?? 0D) != 0D || spacing.Shadow != null;

        private static IReadOnlyList<NativeHeaderFooterStyledReplacement>? CreateNativeHeaderFooterSpacingReplacements(
            WordParagraph paragraph, NativeFontMap? fontMap) {
            var replacements = new List<NativeHeaderFooterStyledReplacement>();
            bool hasSpacing = HasNativeTextSpacing(
                ResolveNativeTextRunStyle(paragraph, nativeFontMap: fontMap).TextSpacing);
            bool hasLiteralPageTokens = false;
            var pageNumberStyles = new HashSet<string>();
            foreach (var item in GetNativeHeaderFooterVisibleTextRuns(paragraph)) {
                hasSpacing |= ResolveNativeTextRunStyle(item.Run, paragraph, nativeFontMap: fontMap).SmallCaps;
                if (item.IsField && item.Text == "{page}") pageNumberStyles.Add(item.FieldStyle.ToString()!);
                foreach (NativeHeaderFooterStyledReplacement replacement in CreateNativeHeaderFooterSpacingReplacements(
                    paragraph, item.Run, item.Text, item.IsField, item.FieldStyle, fontMap)) {
                    hasSpacing |= replacement.StyledRun.HorizontalTextScaling != 100D || (replacement.StyledRun.CharacterSpacing.ToPoints()) != 0D ||
                        replacement.StyledRun.BaselineShift != 0D || replacement.StyledRun.ScriptLineBox != default;
                    hasSpacing |= replacement.StyledRun.FeatureSettings.TryGetValue("kern", out int kerning) && kerning != 0;
                    hasSpacing |= new[] { "liga", "clig", "dlig", "hlig" }.Any(feature =>
                        replacement.StyledRun.FeatureSettings.TryGetValue(feature, out int enabled) && enabled != 0);
                    string text = replacement.SerializedText;
                    hasLiteralPageTokens |= !item.IsField &&
                        (text.IndexOf("{page}", StringComparison.OrdinalIgnoreCase) >= 0 ||
                         text.IndexOf("{pages}", StringComparison.OrdinalIgnoreCase) >= 0 ||
                         text.IndexOf("{documentpages}", StringComparison.OrdinalIgnoreCase) >= 0);
                    replacements.Add(replacement);
                }
            }
            // Keep authored braces distinct from fields even when another paragraph enables styled output, and page numbers of one
            // paragraph that differ in format apart.
            return hasSpacing || hasLiteralPageTokens || pageNumberStyles.Count > 1 ? replacements : null;
        }

        private static IEnumerable<(WordParagraph Run, string Text, bool IsField, OfficeIMO.Pdf.PdfPageNumberStyle? FieldStyle)> GetNativeHeaderFooterVisibleTextRuns(WordParagraph paragraph) {
            var serializedRuns = new List<(OfficeXmlNode Run, string Text, bool IsField, OfficeXmlNode SourceChild, OfficeIMO.Pdf.PdfPageNumberStyle? FieldStyle)>();
            return TryBuildNativeHeaderFooterParagraphText(paragraph, out _, out _, serializedRuns)
                ? serializedRuns.Select(item => {
                    OfficeXmlNode sourceParagraph = item.Run.Ancestor(WordXml.W, "p");
                    WordParagraph run = paragraph._document.RunView(sourceParagraph.Exists ? sourceParagraph : paragraph.Node(), ApplyNativeTrackedChangeMarkup(item.Run, item.Run, item.IsField));
                    return (item.SourceChild.IsNone ? run : CreateNativeRunContentView(run, new[] { item.SourceChild }), item.Text, item.IsField, item.FieldStyle);
                })
                : GetNativeRuns(paragraph).Select(run => (run, run.Text, false, default(OfficeIMO.Pdf.PdfPageNumberStyle?)));
        }

        private static IEnumerable<NativeHeaderFooterStyledReplacement> CreateNativeHeaderFooterSpacingReplacements(
            WordParagraph paragraph, WordParagraph run, string sourceText, bool fieldToken, OfficeIMO.Pdf.PdfPageNumberStyle? fieldStyle, NativeFontMap? fontMap) {
            if (IsNativeHiddenTextRun(run, paragraph) || string.IsNullOrEmpty(sourceText)) yield break;
            NativeResolvedTextStyle style = ResolveNativeTextRunStyle(run, paragraph, nativeFontMap: fontMap);
            if (fieldToken) {
                yield return new NativeHeaderFooterStyledReplacement(sourceText, CreateNativeHeaderFooterStyledTextRun(sourceText, style, 0D), true, fieldStyle);
                yield break;
            }
            foreach (NativeCasedTextSegment segment in GetNativeCasedTextSegments(sourceText, style))
                yield return new NativeHeaderFooterStyledReplacement(segment.Text, CreateNativeHeaderFooterStyledTextRun(segment.Text, segment.Style, 0D));
        }
    }
}
