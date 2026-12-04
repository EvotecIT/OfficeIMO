using System.Globalization;
using OfficeIMO.Pdf;
using OfficeIMO.Drawing;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Pdf;

/// <summary>Writes prepared report pages through the OfficeIMO PDF engine.</summary>
public static class ReportPdfExtensions {
    private const double MinimumSubstituteWidthRatio = .90;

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
                            if (placed is PlacedReportImage image) {
                                var rectangle = image.Rectangle;
                                canvas.Image(image.Bytes, OfficeLength.Points(rectangle.Left), OfficeLength.Points(rectangle.Top),
                                    OfficeLength.Points(rectangle.Width), OfficeLength.Points(rectangle.Height));
                                continue;
                            }
                            if (placed is not PlacedReportText item) {
                                throw new ReportException("REPORT_PDF_ITEM", "Page", "The page contains an unsupported drawing item.");
                            }
                            var bounds = item.Rectangle;
                            if (RuleHeight(item.Decoration.Top) + RuleHeight(item.Decoration.Bottom) > bounds.Height) {
                                throw new ReportException("REPORT_PDF_LAYOUT", "Textbox", "The horizontal rules exceed the text box height.");
                            }
                            PaintTextBox(canvas, item);
                            double textLeftInset = page.UseStandardFontMetrics && item.Alignment == ReportTextAlignment.Left
                                ? StandardLeftInset(item) : 0D;
                            string text = item.ClipOverflow ? FixedFieldText(item, textLeftInset) : item.Value;
                            if (text.Length == 0) {
                                continue;
                            }

                            var style = new PdfCanvasTextBoxStyle {
                                Background = null,
                                BorderColor = null,
                                TextColor = Color(item.Appearance.TextRgb ?? (page.UseStandardFontMetrics ? 0 : null)),
                                PaddingX = OfficeLength.Points(0),
                                PaddingY = OfficeLength.Points(0),
                                Align = item.Alignment switch {
                                    ReportTextAlignment.Center => OfficeAlignment.Center,
                                    ReportTextAlignment.Right => OfficeAlignment.Right,
                                    _ => OfficeAlignment.Left
                                },
                                Font = PdfStandardFont.Helvetica,
                                FontSize = OfficeLength.Points(item.FontSize),
                                TextLeftInset = textLeftInset,
                                LineHeight = page.UseStandardFontMetrics
                                    ? OfficeLength.Points(Math.Min(bounds.Height, 1.2 * item.FontSize)) : null,
                            };
                            var run = (item.Bold, item.Appearance.Italic) switch {
                                (true, true) => PdfTextRun.BoldItalic(text),
                                (true, false) => PdfTextRun.Bolded(text),
                                (false, true) => PdfTextRun.Italicized(text),
                                _ => PdfTextRun.Normal(text)
                            };
                            if (item.Decoration.Underline) run.SetUnderline();
                            var runs = new[] { run };
                            if (page.UseStandardFontMetrics) AdjustSubstituteMetrics(item, text, style, run);
                            canvas.TextBox(runs,
                                OfficeLength.Points(bounds.Left), OfficeLength.Points(bounds.Top),
                                OfficeLength.Points(bounds.Width), OfficeLength.Points(bounds.Height),
                                style, diagnosticHandler: diagnostic => {
                                    throw new ReportException("REPORT_PDF_LAYOUT", FormattableString.Invariant(
                                        $"Textbox at ({bounds.Left}, {bounds.Top}) with size {bounds.Width} × {bounds.Height} pt"),
                                        diagnostic.Message);
                                });
                        }
                    }));
            }
        }, options);
        pdf.Save(destination, cancellationToken: cancellationToken);
    }

    private static PdfStandardFont FontFace(PlacedReportText item) =>
        (item.Bold, item.Appearance.Italic) switch {
            (true, true) => PdfStandardFont.HelveticaBoldOblique,
            (true, false) => PdfStandardFont.HelveticaBold,
            (false, true) => PdfStandardFont.HelveticaOblique,
            _ => PdfStandardFont.Helvetica
        };

    private static double StandardLeftInset(PlacedReportText item) {
        double inset = PdfWriter.GetStandardTextLeftInset(item.Value, FontFace(item), item.FontSize);
        return inset > 0D && inset + .02 < item.Rectangle.Width / 2 ? inset + .02 : 0D;
    }

    private static string FixedFieldText(PlacedReportText item, double textLeftInset) {
        string text = item.Value;
        var face = FontFace(item);
        double width = item.Rectangle.Width - textLeftInset - .02;
        int newline = text.IndexOfAny(new[] { '\r', '\n' });
        if (newline >= 0) text = text.Substring(0, newline);
        if (width >= MinimumSubstituteWidthRatio * PdfWriter.GetStandardTextAdvance(text, face, item.FontSize)) return text;
        int[] starts = StringInfo.ParseCombiningCharacters(text);
        int first = 0;
        int last = starts.Length - 1;
        while (first < last) {
            int position = first + (last - first + 1) / 2;
            if (PdfWriter.GetStandardTextAdvance(text.Substring(0, starts[position]), face, item.FontSize) <= width) {
                first = position;
            } else {
                last = position - 1;
            }
        }
        return starts.Length == 0 ? text : text.Substring(0, starts[first]);
    }

    private static void AdjustSubstituteMetrics(PlacedReportText item, string text, PdfCanvasTextBoxStyle style, PdfTextRun run) {
        var bounds = item.Rectangle;
        var face = FontFace(item);
        if (item.IsFieldHeading || item.ClipOverflow) {
            double advance = PdfWriter.GetStandardTextAdvance(text, face, item.FontSize);
            double availableWidth = bounds.Width - style.TextLeftInset - .02;
            if (advance > availableWidth && availableWidth >= MinimumSubstituteWidthRatio * advance) {
                // Preserve the text and its fixed column when the substitute face is slightly wider.
                run.SetHorizontalTextScaling(100 * availableWidth / advance);
            }
        }
        double inset = PdfWriter.GetStandardTextTopInset(text, face, item.FontSize);
        if (item.Decoration.Top != ReportLineStyle.None) {
            inset += (int)item.Decoration.Top - .25;
        }
        if (inset > .01 && inset < bounds.Height / 2) {
            // Move the baseline within the original clip to accommodate taller substitute glyphs.
            style.TextTopInset = inset + .02;
            style.LineHeight = OfficeLength.Points(Math.Min(bounds.Height - style.TextTopInset, 1.2 * item.FontSize));
        }
    }

    private static void PaintTextBox(PdfPageCanvas canvas, PlacedReportText item) {
        var bounds = item.Rectangle;
        var appearance = item.Appearance;
        if (appearance.Shadow) {
            var shadow = OfficeShape.Rectangle(bounds.Width, bounds.Height);
            shadow.FillColor = OfficeColor.FromRgb(0, 0, 0);
            canvas.Shape(shadow, OfficeLength.Points(bounds.Left + appearance.ShadowOffset),
                OfficeLength.Points(bounds.Top + appearance.ShadowOffset));
        }
        if (appearance.BackgroundRgb.HasValue || appearance.Frame) {
            double inset = appearance.Frame ? .5 : 0;
            var box = OfficeShape.Rectangle(bounds.Width - 2 * inset, bounds.Height - 2 * inset);
            box.FillColor = Color(appearance.BackgroundRgb ?? (appearance.Shadow ? 0xffffff : null));
            box.StrokeColor = appearance.Frame ? OfficeColor.FromRgb(0, 0, 0) : null;
            box.StrokeWidth = 1;
            canvas.Shape(box, OfficeLength.Points(bounds.Left + inset), OfficeLength.Points(bounds.Top + inset));
        }
        DrawRule(canvas, bounds, bounds.Top, item.Decoration.Top, 1);
        DrawRule(canvas, bounds, bounds.Top + bounds.Height, item.Decoration.Bottom, -1);
    }

    private static OfficeColor? Color(int? rgb) =>
        rgb is int value ? OfficeColor.FromRgb((byte)(value >> 16), (byte)(value >> 8), (byte)value) : null;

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
