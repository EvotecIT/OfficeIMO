using System.Globalization;
using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {
    public static partial class WordPdfConverterExtensions {
        /// <summary>A bullet picture ready for PDF, with the size its proportions come from.</summary>
        private sealed record NativePictureBullet(byte[] Bytes, double Width, double Height);

        /// <summary>Reads the bullet pictures the lists of a document show and reports those that can't be drawn.</summary>
        private static Dictionary<int, NativePictureBullet> PrepareNativePictureBullets(WordDocument document,
            IReadOnlyDictionary<WordParagraph, WordDocumentTraversal.ResolvedListMarker> markers, WordPdfExportOptions? options) {
            var pictures = new Dictionary<int, NativePictureBullet>();
            foreach (int id in WordDocumentTraversal.GetPictureBulletIds(markers.Values)) {
                if (WordDocumentTraversal.ReadPictureBullet(document, id) is { } bytes &&
                    TryPrepareNativePdfImageBytes(bytes, out byte[] prepared, out _, options?.CancellationToken ?? default) &&
                    OfficeImageReader.TryIdentifyByContent(prepared, null, out OfficeImageInfo info) && info.Width > 0 && info.Height > 0)
                    pictures[id] = new NativePictureBullet(prepared, info.Width, info.Height);
            }
            if (options == null) return pictures;
            foreach (int id in WordDocumentTraversal.GetPictureBulletIds(markers
                .Where(pair => pair.Value.PictureBulletId is { } used && !pictures.ContainsKey(used) && IsNativeRenderedListStoryParagraph(document, pair.Key))
                .Select(pair => pair.Value)))
                AddNativeExportWarning(options, "native-picture-bullet-text-fallback", "list marker",
                    "Picture bullet " + id.ToString(CultureInfo.InvariantCulture) + " could not be read and is represented by a text bullet in PDF output.");
            return pictures;
        }

        /// <summary>
        /// The bullet picture of a paragraph in place of its text marker. It stands on the baseline and raises
        /// the line when it is taller than the text; the font of the list level has no part in the line height.
        /// </summary>
        private static PdfCore.PdfTextRun ApplyNativePictureBullet(PdfCore.PdfTextRun marker, WordDocumentTraversal.ListInfo info, NativeFontMap? nativeFontMap) {
            if (info.PictureBulletId is not { } id || nativeFontMap?.PictureBullets == null ||
                !nativeFontMap.PictureBullets.TryGetValue(id, out NativePictureBullet? picture) || marker.FontSize is not { } fontSize) return marker;
            (double width, double height) = WordDocumentTraversal.GetPictureBulletSize(fontSize.ToPoints(), picture.Width, picture.Height);
            PdfCore.PdfTextRun run = PdfCore.PdfTextRun.Inline(new PdfCore.PdfInlineImage(picture.Bytes, OfficeLength.Points(width), OfficeLength.Points(height),
                new PdfCore.PdfImageStyle { Fit = OfficeImageFit.Stretch, ScaleDownToFit = false, AltText = marker.Text }, OfficeLength.Points(marker.BaselineShift)) {
                AllowFrameOverflow = true, PaintsAboveExactLine = true, SearchableText = marker.Text
            }, marker);
            run.ScriptLineBox = new PdfCore.PdfScriptLineBox(double.Epsilon, 0D);
            return run;
        }
    }
}
