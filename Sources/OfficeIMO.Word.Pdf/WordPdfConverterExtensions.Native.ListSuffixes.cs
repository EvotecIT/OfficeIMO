using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {
    public static partial class WordPdfConverterExtensions {
        private static bool IgnoresNativeNumberingIndentStop(WordParagraph paragraph) =>
            !paragraph._document.CompatibilitySettings.UsesIndentAsHangingTabStop;

        private static double ResolveNativeListTabBodyPosition(WordParagraph paragraph,
            double markerEnd, double textIndent, NativeDocumentDefaults nativeDefaults) {
            double? indentStop = !IgnoresNativeNumberingIndentStop(paragraph) && markerEnd <= textIndent + 0.01D
                ? textIndent : null;
            OfficeXmlNode levelTabs = WordDocumentTraversal.GetListInfo(paragraph)?.LevelTabStopsNode() ?? default;
            foreach (WordTabStop tabStop in GetNativeParagraphEffectiveTabStops(paragraph, levelTabs)
                .Where(tab => IsNativeRenderableTextTabStop(tab.Alignment))
                .OrderBy(tab => tab.Position)) {
                double position = tabStop.Position.ToPoints();
                if (position > markerEnd + 0.01D) return indentStop.HasValue ? Math.Min(position, indentStop.Value) : position;
            }
            if (indentStop.HasValue) return indentStop.Value;
            double interval = nativeDefaults.DefaultTabStopWidth ?? 36D;
            return (Math.Floor(markerEnd / interval) + 1D) * interval;
        }

        private static double ResolveNativeInlineListMarkerColumnWidth(WordParagraph paragraph,
            string marker, PdfCore.PdfParagraphStyle paragraphStyle,
            NativeDocumentDefaults nativeDefaults, NativeFontMap nativeFontMap) {
            double width = Math.Max(0D, -paragraphStyle.FirstLineIndent.ToPoints());
            WordDocumentTraversal.ListInfo? info = WordDocumentTraversal.GetListInfo(paragraph);
            if (marker.Length == 0 || info == null || info.Value.LevelSuffix is WordListLevelSuffix.Space or WordListLevelSuffix.Nothing)
                return width;
            NativeResolvedTextStyle textStyle = ResolveNativeListMarkerTextStyle(paragraph, default, nativeDefaults, nativeFontMap);
            PdfCore.PdfTextRun markerRun = CreateNativeListMarkerTextRun(marker, paragraph, textStyle, nativeFontMap, includeSuffix: false);
            double markerWidth = nativeFontMap.MeasureText(markerRun)
                ?? EstimateNativeListMarkerWidth(marker, (markerRun.FontSize?.ToPoints()) ?? nativeDefaults.FontSize,
                    ResolveNativeListMarkerTextSpacing(info.Value, textStyle.ListMarkerTextSpacing));
            if (info.Value.LegacySpacing is { } legacy) return ResolveNativeLegacyMarkerWidth(legacy, markerWidth);
            double markerStart = paragraphStyle.IndentStart.ToPoints() + paragraphStyle.FirstLineIndent.ToPoints();
            double bodyPosition = ResolveNativeListTabBodyPosition(paragraph, markerStart + markerWidth,
                paragraphStyle.IndentStart.ToPoints(), nativeDefaults);
            return Math.Max(0D, bodyPosition - markerStart);
        }

        // Word 95's numbering reserves a least width for the marker and never reaches for a tab stop.
        private static double ResolveNativeLegacyMarkerWidth((int Space, int Indent) legacy, double markerWidth) =>
            Math.Max(markerWidth + legacy.Space / 20D, legacy.Indent / 20D);

        private static bool HasNativeIndependentListTabAdvance(WordParagraph paragraph, string marker,
            NativeDocumentDefaults nativeDefaults, NativeFontMap nativeFontMap) {
            var paragraphStyle = new PdfCore.PdfParagraphStyle();
            ApplyNativeInlineListIndent(paragraph, paragraphStyle);
            ApplyNativeInlineListMarkerAlignment(paragraph, marker, paragraphStyle, nativeDefaults, nativeFontMap);
            double advance = ResolveNativeInlineListMarkerColumnWidth(paragraph, marker, paragraphStyle,
                nativeDefaults, nativeFontMap);
            return Math.Abs(advance - Math.Max(0D, -paragraphStyle.FirstLineIndent.ToPoints())) > 0.01D;
        }

        // Word emits the numbering space in Arial at the marker's size,
        // independently of the marker and paragraph-mark font families.
        private static double ResolveNativeListSpaceSuffixWidth(WordParagraph paragraph,
            NativeDocumentDefaults nativeDefaults, NativeFontMap? nativeFontMap,
            NativeTableRunStyleDefaults tableRunStyleDefaults = default) {
            PdfCore.PdfTextRun space = CreateNativeListSpaceSuffixTextRun(paragraph, nativeDefaults, nativeFontMap,
                out double fontSize, out NativeTextSpacing spacing, tableRunStyleDefaults);
            return Math.Max(0D, nativeFontMap?.MeasureText(space)
                ?? EstimateNativeListMarkerWidth(" ", fontSize, spacing));
        }

        private static PdfCore.PdfTextRun CreateNativeListSpaceSuffixTextRun(WordParagraph paragraph,
            NativeDocumentDefaults nativeDefaults, NativeFontMap? nativeFontMap,
            out double fontSize, out NativeTextSpacing spacing,
            NativeTableRunStyleDefaults tableRunStyleDefaults = default) {
            NativeResolvedTextStyle style = ResolveNativeListMarkerTextStyle(paragraph, tableRunStyleDefaults, nativeDefaults, nativeFontMap);
            WordDocumentTraversal.ListInfo? info = WordDocumentTraversal.GetListInfo(paragraph);
            fontSize = info?.MarkerFontSize ?? style.FontSize ?? nativeDefaults.FontSize;
            spacing = info.HasValue
                ? ResolveNativeListMarkerTextSpacing(info.Value, style.ListMarkerTextSpacing) : style.ListMarkerTextSpacing;
            PdfCore.PdfStandardFont font = TryResolveNativeMappedFont("Arial", nativeFontMap, out var mappedFont)
                ? mappedFont : PdfCore.PdfStandardFont.Helvetica;
            string? family = nativeFontMap?.TryGetNamedFontFamily("Arial", out string? namedFamily) == true
                ? namedFamily : null;
            NativeListMarkerRevision? revision = GetNativeListMarkerRevision(paragraph) is { CoversSuffix: true } covering ? covering : null;
            return spacing.ApplyTo(new PdfCore.PdfTextRun(" ", underline: revision?.Deleted == false,
                strikethrough: revision?.Deleted == true, color: revision?.Color,
                underlineStyle: revision?.Deleted == false ? revision.Value.Style : global::OfficeIMO.OfficeTextDecorationStyle.None,
                strikethroughStyle: revision?.Deleted == true ? revision.Value.Style : global::OfficeIMO.OfficeTextDecorationStyle.None,
                fontSize: global::OfficeIMO.OfficeLength.Points(fontSize), standardFont: font, fontFamily: family) { ContributesLineBoxDescent = false }, fontSize);
        }
    }
}
