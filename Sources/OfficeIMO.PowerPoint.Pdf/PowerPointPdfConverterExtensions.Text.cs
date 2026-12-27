using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;
using PptCore = OfficeIMO.PowerPoint;

namespace OfficeIMO.PowerPoint.Pdf;

public static partial class PowerPointPdfConverterExtensions {
    private static void RenderTextBox(PdfCore.PdfPageCanvas canvas, PptCore.PowerPointTextBox textBox, double x, double y, double width, double height, int slideNumber, double pageWidth, double pageHeight, PowerPointPdfExportOptions options, bool grouped) {
        var diagnostics = new List<OfficeDiagnostic>();
        OfficeDrawing drawing = PptCore.PowerPointSlideImageRenderer.CreateTextBoxDrawing(
            textBox, width, height, diagnostics, options.NativeTextMeasure!, options.NativeTextDefaultFontFamily, options.CancellationToken);
        // A box that grew with its text can reach past the slide. A group is already cut off there, and its members have other coordinates.
        bool grewPastSlide = !grouped && (drawing.Width > width && x + drawing.Width > pageWidth || drawing.Height > height && y + drawing.Height > pageHeight);
        void Paint(Action<PdfCore.PdfPageCanvas> content) {
            if (grewPastSlide) canvas.Clip(OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Points(pageWidth), OfficeLength.Points(pageHeight), content);
            else content(canvas);
        }
        Paint(target => {
            bool renderedGeometry = options.Includes(PowerPointPdfContent.AutoShapes) && RenderTextBoxGeometry(
                target, textBox, x, y, drawing.Width, drawing.Height, slideNumber, options);
            if (!renderedGeometry) RenderTextBoxFrame(target, textBox, x, y, drawing.Width, drawing.Height, slideNumber, options);
        });
        foreach (OfficeDiagnostic diagnostic in diagnostics) {
            string code = diagnostic.Code switch {
                "powerpoint-text-overflow" => "text-box-overflow",
                "powerpoint-text-padding" => "text-box-padding",
                PptCore.PowerPointImageExportDiagnosticCodes.SmallCapsApproximated => "small-caps-approximation",
                PptCore.PowerPointImageExportDiagnosticCodes.BaselinePercentApproximated => "baseline-percent-approximation",
                _ => diagnostic.Code
            };
            if (code == "text-box-overflow") {
                AddWarning(options, slideNumber, code, diagnostic.Message,
                    new PdfCore.PdfLayoutDiagnostic(PdfCore.PdfLayoutDiagnosticKind.Overflow, "PowerPointTextBox",
                        diagnostic.Message, global::OfficeIMO.OfficeLength.Points(x), global::OfficeIMO.OfficeLength.Points(y), global::OfficeIMO.OfficeLength.Points(width), global::OfficeIMO.OfficeLength.Points(height)), diagnostic.LossKind);
            } else {
                AddWarning(options, slideNumber, code, diagnostic.Message, lossKind: diagnostic.LossKind);
            }
        }
        foreach (PptCore.PowerPointTextRun run in textBox.Paragraphs.SelectMany(paragraph => paragraph.InlineNodes)
                     .Where(node => node.Run != null).Select(node => node.Run!)) {
            if (run.Hyperlink is { IsAbsoluteUri: false } link)
                ResolveSlideLinkDestination(link, slideNumber, options, "text run");
        }
        RemoveUnavailableDrawingSlideLinks(drawing, options);
        // The authored frame is not a clipping boundary for PowerPoint text.
        // Retain finite overflow coordinates without enlarging or rescaling that frame.
        if (drawing.Elements.Count > 0) Paint(target => target.DrawingForClippedRendering(drawing, x, y, drawing.Width, drawing.Height));
    }

    private static void RenderTextBoxFrame(PdfCore.PdfPageCanvas canvas, PptCore.PowerPointTextBox textBox, double x, double y, double width, double height,
        int slideNumber, PowerPointPdfExportOptions options) {
        OfficeShape frame = OfficeShape.Rectangle(width, height);
        ApplyShapeAppearance(textBox, frame, slideNumber, options);
        if (!frame.FillColor.HasValue && frame.FillGradient == null && frame.FillRadialGradient == null
            && !frame.StrokeColor.HasValue) return;
        PptCore.PowerPointSlideImageRenderer.ApplyShapeTransformForExport(frame, textBox, width, height);
        canvas.Shape(frame, global::OfficeIMO.OfficeLength.Points(x), global::OfficeIMO.OfficeLength.Points(y));
    }

}
