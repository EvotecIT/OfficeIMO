using System.Globalization;
using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {
    public static partial class WordPdfConverterExtensions {
        /// <summary>A bullet picture prepared for PDF once and shared by its markers, with the size its proportions come from.</summary>
        private sealed record NativePictureBullet(PdfCore.PdfDocument.PreparedImage Image, double Width, double Height);

        /// <summary>
        /// The bullet pictures of a document, read when a marker that shows one is drawn. So a picture that can't be read
        /// is only reported when the output has a text bullet in its place, in a note too.
        /// </summary>
        private sealed class NativePictureBullets(WordDocument document, WordPdfExportOptions? options) {
            private readonly Dictionary<int, NativePictureBullet?> _pictures = new();
            private readonly HashSet<int> _reported = new();

            internal NativePictureBullet? Find(int id) {
                if (!_pictures.TryGetValue(id, out NativePictureBullet? picture)) {
                    if (WordDocumentTraversal.ReadPictureBullet(document, id) is { } bytes &&
                        TryPrepareNativePdfImageBytes(bytes, out byte[] prepared, out _, options?.CancellationToken ?? default) &&
                        OfficeImageReader.TryIdentifyByContent(prepared, null, out OfficeImageInfo info) && info.Width > 0 && info.Height > 0)
                        picture = new NativePictureBullet(PdfCore.PdfDocument.PrepareImageKeepingSvg(prepared), info.Width, info.Height);
                    _pictures[id] = picture;
                }
                if (picture == null) ReportTextFallback(id);
                return picture;
            }

            internal void ReportTextFallback(int id) {
                if (options != null && _reported.Add(id))
                    AddNativeExportWarning(options, "native-picture-bullet-text-fallback", "list marker",
                        "Picture bullet " + id.ToString(CultureInfo.InvariantCulture) + " could not be drawn and is represented by a text bullet in PDF output.");
            }
        }

        /// <summary>
        /// The bullet picture of a paragraph in place of its text marker. It stands on the baseline and raises
        /// the line when it is taller than the text; the font of the list level has no part in the line height.
        /// </summary>
        private static PdfCore.PdfTextRun ApplyNativePictureBullet(PdfCore.PdfTextRun marker, WordDocumentTraversal.ListInfo info, NativeFontMap? nativeFontMap) {
            if (info.PictureBulletId is not { } id || marker.FontSize is not { } fontSize ||
                nativeFontMap?.PictureBullets?.Find(id) is not { } picture) return marker;
            (double width, double height) = WordDocumentTraversal.GetPictureBulletSize(fontSize.ToPoints(), picture.Width, picture.Height);
            PdfCore.PdfTextRun run = PdfCore.PdfTextRun.Inline(new PdfCore.PdfInlineImage(picture.Image, OfficeLength.Points(width), OfficeLength.Points(height),
                new PdfCore.PdfImageStyle { Fit = OfficeImageFit.Stretch, ScaleDownToFit = false, AltText = marker.Text }, OfficeLength.Points(marker.BaselineShift), linkUri: null) {
                AllowFrameOverflow = true, PaintsAboveExactLine = true, SearchableText = marker.Text
            }, marker);
            run.ScriptLineBox = new PdfCore.PdfScriptLineBox(double.Epsilon, 0D);
            return run;
        }
    }
}
