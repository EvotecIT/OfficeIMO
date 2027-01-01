using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {
    public static partial class WordPdfConverterExtensions {
        // The numbering level decides the capitals of a label; what it leaves out comes from the paragraph mark, never from the item's text.
        private static (bool Caps, bool SmallCaps) ResolveNativeListMarkerCase(string marker, WordDocumentTraversal.ListInfo info,
            NativeResolvedTextStyle textStyle) {
            // A letter can stand for a sign of the bullet's font.
            if (!info.Ordered && (info.PictureBulletId.HasValue || WordDocumentTraversal.ShouldUseTextFontForMarker(info, marker))) return default;
            bool caps = info.MarkerCaps ?? textStyle.AllCaps;
            return (caps, !caps && (info.MarkerSmallCaps ?? textStyle.SmallCaps));
        }

        private static string ApplyNativeListMarkerCase(string marker, WordDocumentTraversal.ListInfo info, NativeResolvedTextStyle textStyle) =>
            ResolveNativeListMarkerCase(marker, info, textStyle).Caps ? marker.ToUpperInvariant() : marker;

        /// <summary>Capitals of one size for a label that is a single run.</summary>
        private static string CapitalizeNativeListMarker(string marker, WordDocumentTraversal.ListInfo info, NativeResolvedTextStyle textStyle) =>
            ResolveNativeListMarkerCase(marker, info, textStyle) is (false, false) ? marker : marker.ToUpperInvariant();

        /// <summary>Whether a label needs letters of two sizes.</summary>
        private static bool HasNativeSmallCapsListMarker(string marker, WordDocumentTraversal.ListInfo info, NativeResolvedTextStyle textStyle) =>
            ResolveNativeListMarkerCase(marker, info, textStyle).SmallCaps && marker.Any(char.IsLower);

        /// <summary>The runs a label is painted in: the struck one it had before the tracked changes, when that differs, and its own.</summary>
        private static IReadOnlyList<PdfCore.PdfTextRun> CreateNativeListMarkerRuns(PdfCore.PdfTextRun markerRun, WordParagraph paragraph,
            NativeResolvedTextStyle textStyle, NativeFontMap? nativeFontMap) {
            WordDocumentTraversal.ListInfo? info = WordDocumentTraversal.GetListInfo(paragraph);
            IReadOnlyList<PdfCore.PdfTextRun> runs = SplitNativeListMarkerCase(markerRun, info, textStyle);
            return info?.Former is not { } former ? runs : SplitNativeListMarkerCase(CreateNativeListMarkerTextRun(former.Marker, paragraph, textStyle,
                nativeFontMap, includeSuffix: false, former: true), former.Info, textStyle).Concat(runs).ToArray();
        }

        /// <summary>The runs of one label: more than one when small capitals make its letters smaller than the rest.</summary>
        private static IReadOnlyList<PdfCore.PdfTextRun> SplitNativeListMarkerCase(PdfCore.PdfTextRun markerRun, WordDocumentTraversal.ListInfo? listInfo,
            NativeResolvedTextStyle textStyle) {
            if (markerRun.InlineElement != null || markerRun.Text is not { Length: > 0 } text || markerRun.FontSize is not { } size ||
                listInfo is not { } info || !HasNativeSmallCapsListMarker(text, info, textStyle)) return new[] { markerRun };
            double fullSize = size.ToPoints();
            var runs = new List<PdfCore.PdfTextRun>();
            foreach (NativeCasedTextSegment segment in GetNativeCaseSegments(text, textStyle with { AllCaps = false, SmallCaps = true, FontSize = fullSize, EffectiveFontSize = fullSize })) {
                PdfCore.PdfTextRun run = markerRun.WithText(segment.Text).WithScaledFontSize(segment.Style.EffectiveFontSize / fullSize, size)
                    .WithCharacterSpacing(markerRun.CharacterSpacing);
                run.BaselineShift = markerRun.BaselineShift;
                runs.Add(run);
            }
            // The line keeps the height of the full size when no letter has it.
            if (runs.All(run => run.FontSize != size))
                runs.Add(new PdfCore.PdfTextRun(string.Empty, bold: markerRun.Bold, italic: markerRun.Italic, fontSize: size,
                    standardFont: markerRun.StandardFont, fontFamily: markerRun.FontFamily) { IsLineBoxStrut = true, ContributesLineBoxDescent = false });
            return runs;
        }

        private static double? MeasureNativeListMarker(PdfCore.PdfTextRun markerRun, WordParagraph paragraph, NativeResolvedTextStyle textStyle,
            NativeFontMap? nativeFontMap) {
            double width = 0D;
            foreach (PdfCore.PdfTextRun run in CreateNativeListMarkerRuns(markerRun, paragraph, textStyle, nativeFontMap)) {
                if (run.IsLineBoxStrut) continue;
                if (nativeFontMap?.MeasureText(run) is not { } runWidth) return null;
                width += runWidth;
            }
            return width;
        }
    }
}
