using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {
    public static partial class WordPdfConverterExtensions {
        private static (IReadOnlyList<PdfCore.PdfTextRun> Runs, double AnchorShift) CreateNativeCellListMarkerRuns(
            string marker, WordParagraph paragraph, NativeTableStyleDefaults tableStyleDefaults,
            NativeDocumentDefaults nativeDefaults, double leftIndent, double firstLineIndent, NativeFontMap? nativeFontMap) {
            using NativePaintedPanelScope panel = EnterNativeCellParagraphPanel(paragraph);
            NativeResolvedTextStyle textStyle = ResolveNativeListMarkerTextStyle(paragraph, tableStyleDefaults.RunStyle, nativeDefaults, nativeFontMap);
            WordDocumentTraversal.ListInfo? info = WordDocumentTraversal.GetListInfo(paragraph);
            if (info == null) {
                PdfCore.PdfTextRun plain = CreateNativeListMarkerTextRun(marker, paragraph, textStyle, nativeFontMap);
                plain.IsLabel = true;
                return (new[] { plain }, 0D);
            }

            PdfCore.PdfTextRun markerRun = CreateNativeListMarkerTextRun(marker, paragraph, textStyle, nativeFontMap, includeSuffix: false);
            double markerFontSize = (markerRun.FontSize?.ToPoints()) ?? textStyle.FontSize ?? nativeDefaults.FontSize;
            NativeTextSpacing markerSpacing = ResolveNativeListMarkerTextSpacing(info.Value, textStyle.ListMarkerTextSpacing);
            double markerWidth = MeasureNativeListMarker(markerRun, paragraph, textStyle, nativeFontMap)
                ?? EstimateNativeListMarkerWidth(marker, markerFontSize, markerSpacing);
            double suffixWidth = info.Value.LevelSuffix == WordListLevelSuffix.Space
                ? ResolveNativeListSpaceSuffixWidth(paragraph, nativeDefaults, nativeFontMap, tableStyleDefaults.RunStyle)
                : 0D;
            double anchorShift = GetNativeMarkerAnchorShift(info.Value, markerWidth + suffixWidth);
            double trailingOffset = info.Value.LevelSuffix switch {
                WordListLevelSuffix.Nothing => 0D,
                WordListLevelSuffix.Space => suffixWidth,
                _ when info.Value.LegacySpacing is { } legacy => ResolveNativeLegacyMarkerWidth(legacy, markerWidth) - markerWidth,
                _ => Math.Max(0D, ResolveNativeListTabBodyPosition(paragraph,
                    leftIndent + firstLineIndent - anchorShift + markerWidth, leftIndent, nativeDefaults)
                    - (leftIndent + firstLineIndent - anchorShift + markerWidth))
            };

            PdfCore.PdfTextRun? markerStrut = CreateNativeListMarkerFontStrut(marker, paragraph, markerRun, nativeFontMap);
            var result = new List<PdfCore.PdfTextRun>(CreateNativeListMarkerRuns(markerRun, paragraph, textStyle, nativeFontMap));
            if (markerStrut != null) result.Add(markerStrut);
            if (info.Value.LevelSuffix == WordListLevelSuffix.Space)
                result.Add(CreateNativeListSpaceSuffixTextRun(paragraph, nativeDefaults, nativeFontMap,
                    out _, out _, tableStyleDefaults.RunStyle));
            else AddNativeCellListSpacer(result, trailingOffset, paragraph, markerRun);
            foreach (PdfCore.PdfTextRun label in result) label.IsLabel = true;
            return (result, anchorShift);
        }

        private static void AddNativeCellListSpacer(List<PdfCore.PdfTextRun> runs, double width,
            WordParagraph paragraph, PdfCore.PdfTextRun marker) {
            if (width > 0.01D) {
                runs.Add(CreateNativeListMarkerGap(new PdfCore.PdfInlineBox(global::OfficeIMO.OfficeLength.Points(width), global::OfficeIMO.OfficeLength.Points(0.01D),
                    borderWidth: global::OfficeIMO.OfficeLength.Points(0D)) { IsTextSpacer = true }, paragraph, marker));
            }
        }
    }
}
