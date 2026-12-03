using OfficeIMO.Pdf;
using OfficeIMO.Drawing;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Pdf;

/// <summary>Writes prepared report pages through the OfficeIMO PDF engine.</summary>
public static class ReportPdfExtensions {
    /// <summary>Writes prepared pages to a caller-owned stream, leaving it open.</summary>
    public static void SaveAsPdf(this ReportResult report, Stream destination, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(report);
        ArgumentNullException.ThrowIfNull(destination);
        report.Require(ReportOutputs.Pdf);
        cancellationToken.ThrowIfCancellationRequested();
        bool useStandardFontMetrics = report.Pages.Any(page => page.UseStandardFontMetrics);
        PdfCreateOptions? options = useStandardFontMetrics ? new PdfCreateOptions { EmbedDefaultFonts = false } : null;

        using var pdf = PdfDocument.Create(document => {
            foreach (var page in report.Pages) {
                cancellationToken.ThrowIfCancellationRequested();
                document.Page(builder => builder
                    .Size(OfficeLength.Points(page.Width), OfficeLength.Points(page.Height))
                    .Margin(OfficeLength.Points(0))
                    .Canvas(canvas => {
                        foreach (var placed in page.Items) {
                            cancellationToken.ThrowIfCancellationRequested();
                            if (placed is PlacedReportRule rule) {
                                PaintRule(canvas, rule.Rectangle, rule.Rectangle.Top, rule.Thickness);
                                continue;
                            }
                            if (placed is not PlacedReportText item) {
                                throw new ReportException("REPORT_PDF_ITEM", "Page", "The page contains an unsupported drawing item.");
                            }
                            var bounds = item.Rectangle;
                            if (RuleHeight(item.Decoration.Top) + RuleHeight(item.Decoration.Bottom) > bounds.Height) {
                                throw new ReportException("REPORT_PDF_LAYOUT", "Textbox", "The horizontal rules exceed the text box height.");
                            }
                            DrawRule(canvas, bounds, bounds.Top, item.Decoration.Top, 1);
                            DrawRule(canvas, bounds, bounds.Top + bounds.Height, item.Decoration.Bottom, -1);
                            if (item.Value.Length == 0) {
                                continue;
                            }

                            var style = new PdfCanvasTextBoxStyle {
                                Background = null,
                                BorderColor = null,
                                TextColor = page.UseStandardFontMetrics ? OfficeColor.FromRgb(0, 0, 0) : null,
                                PaddingX = OfficeLength.Points(0),
                                PaddingY = OfficeLength.Points(0),
                                Align = item.Alignment switch {
                                    ReportTextAlignment.Center => OfficeAlignment.Center,
                                    ReportTextAlignment.Right => OfficeAlignment.Right,
                                    _ => OfficeAlignment.Left
                                },
                                Font = PdfStandardFont.Helvetica,
                                FontSize = OfficeLength.Points(item.FontSize),
                                LineHeight = page.UseStandardFontMetrics
                                    ? OfficeLength.Points(Math.Min(bounds.Height, 1.2 * item.FontSize)) : null,
                            };
                            var run = item.Bold ? PdfTextRun.Bolded(item.Value) : PdfTextRun.Normal(item.Value);
                            if (item.Decoration.Underline) run.SetUnderline();
                            var runs = new[] { run };
                            if (page.UseStandardFontMetrics) AdjustSubstituteMetrics(item, style, run);
                            canvas.TextBox(runs,
                                OfficeLength.Points(bounds.Left), OfficeLength.Points(bounds.Top),
                                OfficeLength.Points(bounds.Width), OfficeLength.Points(bounds.Height),
                                style, diagnosticHandler: diagnostic => throw new ReportException(
                                    "REPORT_PDF_LAYOUT", FormattableString.Invariant(
                                        $"Textbox at ({bounds.Left}, {bounds.Top}) with size {bounds.Width} × {bounds.Height} pt"), diagnostic.Message));
                        }
                    }));
            }
        }, options);
        pdf.Save(destination, cancellationToken: cancellationToken);
    }

    private static void AdjustSubstituteMetrics(PlacedReportText item, PdfCanvasTextBoxStyle style, PdfTextRun run) {
        var bounds = item.Rectangle;
        var face = item.Bold ? PdfStandardFont.HelveticaBold : PdfStandardFont.Helvetica;
        if (item.IsFieldHeading) {
            double advance = PdfWriter.GetStandardTextAdvance(item.Value, face, item.FontSize);
            if (advance > bounds.Width && bounds.Width >= 0.90 * advance) {
                // Preserve both the heading and its fixed column while using a substitute face.
                run.SetHorizontalTextScaling(100 * (bounds.Width - .02) / advance);
            }
        }
        double inset = PdfWriter.GetStandardTextTopInset(item.Value, face, item.FontSize);
        if (item.Decoration.Top != ReportLineStyle.None) {
            inset += (int)item.Decoration.Top - .25;
        }
        if (inset > .01 && inset < bounds.Height / 2) {
            // Move the baseline within the original clip to accommodate taller substitute glyphs.
            style.TextTopInset = inset + .02;
            style.LineHeight = OfficeLength.Points(Math.Min(bounds.Height - style.TextTopInset, 1.2 * item.FontSize));
        }
    }

    private static void DrawRule(PdfPageCanvas canvas, ReportRectangle bounds, double top, ReportLineStyle rule, int inward) {
        int lines = (int)rule;
        for (int i = 0; i < lines; i++) {
            PaintRule(canvas, bounds, top + (0.25 + i) * inward, 0.5);
        }
    }

    private static void PaintRule(PdfPageCanvas canvas, ReportRectangle bounds, double top, double thickness) {
        var line = OfficeShape.Line(0, 0, bounds.Width, 0);
        line.StrokeColor = OfficeColor.FromRgb(0, 0, 0);
        line.StrokeWidth = thickness;
        canvas.Shape(line, OfficeLength.Points(bounds.Left), OfficeLength.Points(top));
    }

    private static double RuleHeight(ReportLineStyle rule) => rule == ReportLineStyle.None ? 0 : (int)rule - .5;
}
