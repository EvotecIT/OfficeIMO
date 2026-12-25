using System.Globalization;
using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;
using PptCore = OfficeIMO.PowerPoint;

namespace OfficeIMO.PowerPoint.Pdf;

public static partial class PowerPointPdfConverterExtensions {
    private static void ReportOmittedSpeakerNotes(PptCore.PowerPointDocument presentation, PowerPointPdfExportOptions options) {
        if (options.PageLayout != PowerPointPdfPageLayout.Slides && options.Includes(PowerPointPdfContent.SpeakerNotes)) return;
        for (int index = 0; index < presentation.Slides.Count; index++) {
            options.CancellationToken.ThrowIfCancellationRequested();
            PptCore.PowerPointSlide slide = presentation.Slides[index];
            if (!options.IncludesSlide(slide)
                || !slide.Notes.TryGetText(out string notes) || string.IsNullOrWhiteSpace(notes)) continue;
            AddWarning(options, index + 1, "speaker-notes-omitted",
                "Speaker notes are omitted by the selected PDF page layout or IncludeSpeakerNotes setting.",
                lossKind: OfficeConversionLossKind.Omission);
        }
    }

    /// <summary>
    /// Reports slide content the PDF never draws: review comments, the audio or video behind a media
    /// poster, and ink or newer object kinds the shape model does not load. Equations are drawn as text, which is
    /// reported as an approximation.
    /// </summary>
    private static void ReportOmittedSlideContent(PptCore.PowerPointDocument presentation, PowerPointPdfExportOptions options) {
        var commentsBySlide = presentation.InspectReviewComments(options.CancellationToken).Comments
            .GroupBy(comment => comment.SlideNumber)
            .ToDictionary(group => group.Key, group => group.Count());
        for (int index = 0; index < presentation.Slides.Count; index++) {
            options.CancellationToken.ThrowIfCancellationRequested();
            PptCore.PowerPointSlide slide = presentation.Slides[index];
            if (!options.IncludesSlide(slide)) continue;
            int slideNumber = index + 1;

            if (commentsBySlide.TryGetValue(slideNumber, out int comments)) {
                AddWarning(options, slideNumber, OfficeDiagnosticCodes.CommentsOmitted,
                    comments.ToString(CultureInfo.InvariantCulture) + " comment(s), replies included, are not shown in the PDF.",
                    lossKind: OfficeConversionLossKind.Omission);
            }

            int media = slide.Media.Count();
            if (media > 0) {
                AddWarning(options, slideNumber, OfficeDiagnosticCodes.MediaOmitted,
                    media.ToString(CultureInfo.InvariantCulture) + " audio or video clip(s) are not embedded in the PDF; only their poster frames are drawn.",
                    lossKind: OfficeConversionLossKind.Omission);
            }

            foreach ((string message, OfficeConversionLossKind lossKind) in slide.DescribeExportGaps(shape => IsDrawn(shape, options))) {
                AddWarning(options, slideNumber, lossKind == OfficeConversionLossKind.Omission ? "unsupported-shape" : "equation-approximation",
                    message, lossKind: lossKind);
            }
        }
    }

    private static bool IsDrawn(PptCore.PowerPointShape shape, PowerPointPdfExportOptions options) =>
        (!shape.Hidden || options.Includes(PowerPointPdfContent.HiddenShapes)) && shape switch {
            PptCore.PowerPointTextBox => options.Includes(PowerPointPdfContent.TextBoxes),
            PptCore.PowerPointTable => options.Includes(PowerPointPdfContent.Tables),
            _ => true
        };

    private static void AddWarning(PowerPointPdfExportOptions options, int slideNumber, string code, string message,
        PdfCore.PdfLayoutDiagnostic? layoutDiagnostic = null, OfficeConversionLossKind? lossKind = null) {
        var warning = lossKind.HasValue
            ? new PowerPointPdfExportWarning(slideNumber, code, message, layoutDiagnostic, lossKind.Value)
            : new PowerPointPdfExportWarning(slideNumber, code, message, layoutDiagnostic);
        options.Warnings.Add(warning);
        options.Report.Add(warning.ToConversionWarning());
    }

    private static void AddLayoutWarning(
        PowerPointPdfExportOptions options,
        int slideNumber,
        string code,
        string message,
        PdfCore.PdfLayoutDiagnosticKind kind,
        string source,
        string diagnosticMessage,
        double x,
        double y,
        double width,
        double height) {
        AddWarning(
            options,
            slideNumber,
            code,
            message,
            new PdfCore.PdfLayoutDiagnostic(kind, source, diagnosticMessage, global::OfficeIMO.OfficeLength.Points(x), global::OfficeIMO.OfficeLength.Points(y), global::OfficeIMO.OfficeLength.Points(width), global::OfficeIMO.OfficeLength.Points(height)));
    }

    private static void AddPowerPointImageAspectRatioDiagnostic(
        PowerPointPdfExportOptions options,
        int slideNumber,
        byte[] imageBytes,
        OfficeImageSourceCrop crop,
        OfficeImageFit fit,
        double x,
        double y,
        double width,
        double height) {
        if (!options.WarnOnPictureAspectRatioDistortion ||
            fit != OfficeImageFit.Stretch ||
            crop.HasCrop ||
            width <= 0D ||
            height <= 0D ||
            !OfficeImageReader.TryIdentify(imageBytes, fileName: null, out OfficeImageInfo imageInfo) ||
            imageInfo.Width <= 0 ||
            imageInfo.Height <= 0) {
            return;
        }

        if (!OfficeImagePlacement.ExceedsAspectRatioDistortion(imageInfo.Width, imageInfo.Height, width, height, 1.02D)) {
            return;
        }

        AddLayoutWarning(
            options,
            slideNumber,
            "picture-aspect-distortion",
            "Rendered an uncropped PowerPoint picture with Stretch fit into a frame whose aspect ratio differs from the source image. Set PowerPointPdfExportOptions.PictureFit to Contain or Cover to preserve aspect ratio.",
            PdfCore.PdfLayoutDiagnosticKind.SimplifiedContent,
            "PowerPointImage",
            "The mapped PDF picture frame can distort the source image aspect ratio.",
            x,
            y,
            width,
            height);
    }

}
