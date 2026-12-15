using System.Globalization;
using OfficeIMO.Pdf;
using OfficeIMO.Drawing;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Pdf;

/// <summary>Saves reports as PDF files and page images.</summary>
public static partial class ReportPdfExtensions {
    private const double MinimumFixedFieldWidthRatio = .90;

    /// <summary>Saves the report as a PDF.</summary>
    /// <param name="report">The loaded report.</param>
    /// <param name="path">The file to write. An existing file stays untouched when the export fails.</param>
    /// <param name="data">The rows and parameter values, or null to use the ones attached by <see cref="ReportDocument.WithData"/> or saved in the report.</param>
    /// <param name="options">Output settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the export.</param>
    /// <returns>What was written and every difference from the report's layout.</returns>
    public static OfficeConversionReport SaveAsPdf(this ReportDocument report, string path, ReportData? data = null,
        ReportPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        var effective = ReportPdfExportOptions.CreateEffective(options);
        return ReportExporter.Save(report, path, data, effective, ReportOutputs.Pdf, "PDF",
            (result, output, token) => WritePdf(result, output, OfficeLossPolicy.Report, token), cancellationToken);
    }

    /// <summary>Writes the report as a PDF to a stream and leaves the stream open.</summary>
    public static OfficeConversionReport SaveAsPdf(this ReportDocument report, Stream stream, ReportData? data = null,
        ReportPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        var effective = ReportPdfExportOptions.CreateEffective(options);
        return ReportExporter.Save(report, stream, data, effective, ReportOutputs.Pdf, "PDF",
            (result, output, token) => WritePdf(result, output, OfficeLossPolicy.Report, token), cancellationToken);
    }

    /// <summary>Asynchronously saves the report as a PDF.</summary>
    public static Task<OfficeConversionReport> SaveAsPdfAsync(this ReportDocument report, string path, ReportData? data = null,
        ReportPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        var effective = ReportPdfExportOptions.CreateEffective(options);
        return ReportExporter.SaveAsync(report, path, data, effective, ReportOutputs.Pdf, "PDF",
            (result, output, token) => WritePdf(result, output, OfficeLossPolicy.Report, token), cancellationToken);
    }

    /// <summary>Asynchronously writes the report as a PDF to a stream and leaves the stream open.</summary>
    public static Task<OfficeConversionReport> SaveAsPdfAsync(this ReportDocument report, Stream stream, ReportData? data = null,
        ReportPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        var effective = ReportPdfExportOptions.CreateEffective(options);
        return ReportExporter.SaveAsync(report, stream, data, effective, ReportOutputs.Pdf, "PDF",
            (result, output, token) => WritePdf(result, output, OfficeLossPolicy.Report, token), cancellationToken);
    }

    internal static ReportWritten WritePdf(ReportResult report, Stream stream, OfficeLossPolicy lossPolicy, CancellationToken cancellationToken) {
        report.Require(ReportOutputs.Pdf);
        var titleFitDiagnostics = lossPolicy == OfficeLossPolicy.Report ? new List<OfficeDiagnostic>() : null;
        using var pdf = CreateDocument(report.Pages, UsesStandardFonts(report, cancellationToken), cancellationToken, titleFitDiagnostics, report.WorkLimit);
        pdf.Save(stream, cancellationToken: cancellationToken);
        return new ReportWritten(report.PageCount, titleFitDiagnostics);
    }

    private static bool UsesStandardFonts(ReportResult report, CancellationToken token) {
        if (report.Pages.Any(page => page.UseStandardFontMetrics)) return true;
        // ReportViewer uses Helvetica for the default Arial run. Keep the document font
        // for the whole report if any run needs Unicode, wrapping or a tighter box.
        var options = new PdfCreateOptions { EmbedDefaultFonts = false };
        var style = new PdfCanvasTextBoxStyle {
            Font = PdfStandardFont.Helvetica,
            PaddingLeft = OfficeLength.Points(0),
            PaddingRight = OfficeLength.Points(0),
            PaddingTop = OfficeLength.Points(0),
            PaddingBottom = OfficeLength.Points(0)
        };
        foreach (var page in report.Pages) {
            token.ThrowIfCancellationRequested();
            if (!page.UseRdlTextMetrics) return false;
            foreach (var item in page.Items.OfType<PlacedReportText>()) {
                token.ThrowIfCancellationRequested();
                if (item.Value.Length == 0) continue;
                if (item.WrappedText is not null || item.StyledRuns is not null || item.ContentPadding != 0
                    || item.Bold || item.Appearance.Italic || item.Value.Any(ch => ch is < ' ' or > '~')
                    || item.Rectangle.Height < 1.4 * item.FontSize) return false;
                // The canvas composes kerning pairs before deciding where to wrap.
                // A nominal font advance can fit while the actual line does not.
                style.FontSize = OfficeLength.Points(item.FontSize);
                var run = TextRun(item.Value, item.Bold, item);
                var line = style.MeasureLine(run, options, cancellationToken: token);
                if (line is not { CanEncode: true } || line.Advance > item.Rectangle.Width - .02) return false;
            }
        }
        return report.Pages.Count != 0;
    }

    private static PdfDocument CreateDocument(IReadOnlyList<ReportPage> pages, bool useStandardFonts, CancellationToken cancellationToken,
        List<OfficeDiagnostic>? titleFitDiagnostics = null, long remainingTitleFitWork = 0) {
        cancellationToken.ThrowIfCancellationRequested();
        var options = new PdfCreateOptions();
        if (useStandardFonts) options.EmbedDefaultFonts = false;
        if (!useStandardFonts && pages.Any(page => page.Items.OfType<PlacedReportText>().Any(item => item.Value.Any(ch => ch > 255)))) {
            options.TextFallbacks(PdfTextFallbackFeatures.DocumentFont);
        }

        return PdfDocument.Create(document => {
            foreach (var page in pages) {
                cancellationToken.ThrowIfCancellationRequested();
                document.Page(builder => builder
                    .Size(OfficeLength.Points(page.Width), OfficeLength.Points(page.Height))
                    .Margin(OfficeLength.Points(0))
                    .Canvas(canvas => {
                        foreach (var placed in page.Items) {
                            cancellationToken.ThrowIfCancellationRequested();
                            if (placed is PlacedReportRule rule) {
                                PaintRule(canvas, rule.Rectangle, rule.Rectangle.Top, rule.Thickness, rule.Rectangle.Height, rule.StrokeRgb, rule.DashStyle);
                                continue;
                            }
                            if (placed is PlacedReportFilledBox box) {
                                PaintFilledBox(canvas, box);
                                continue;
                            }
                            if (placed is PlacedReportImage image) {
                                var rectangle = image.Rectangle;
                                canvas.Image(image.Bytes, OfficeLength.Points(rectangle.Left), OfficeLength.Points(rectangle.Top),
                                    OfficeLength.Points(rectangle.Width), OfficeLength.Points(rectangle.Height),
                                    linkUri: image.Hyperlink, linkContents: image.ToolTip, altText: image.ToolTip);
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
                            if (item.ContentPadding > 0) {
                                double padding = item.ContentPadding;
                                bounds = new ReportRectangle(bounds.Left + padding, bounds.Top + padding,
                                    bounds.Width - 2 * padding, bounds.Height - 2 * padding);
                                item = item with { Rectangle = bounds };
                            }
                            bool useSubstituteMetrics = page.UseStandardFontMetrics;
                            string positionedText = item.WrappedText ?? item.Value;
                            double textLeftInset = item.Alignment == ReportTextAlignment.Left && useSubstituteMetrics
                                ? GetLeftInset(PdfStandardFontMetrics.GetLeftInkOverhang(positionedText, FontFace(item), item.FontSize), bounds.Width)
                                : 0D;
                            string text = item.ClipOverflow && !useSubstituteMetrics
                                ? FixedFieldText(positionedText, bounds.Width - textLeftInset - .02,
                                    value => PdfStandardFontMetrics.MeasureWidth(value, FontFace(item), item.FontSize))
                                : positionedText;
                            if (text.Length == 0) {
                                continue;
                            }

                            var style = new PdfCanvasTextBoxStyle {
                                Background = null,
                                BorderColor = null,
                                TextColor = Color(item.Appearance.TextRgb ?? (page.UseStandardFontMetrics || page.UseRdlTextMetrics ? 0 : null)),
                                PaddingLeft = OfficeLength.Points(0),
                                PaddingRight = OfficeLength.Points(0),
                                PaddingTop = OfficeLength.Points(0),
                                PaddingBottom = OfficeLength.Points(0),
                                Alignment = item.Alignment switch {
                                    ReportTextAlignment.Center => OfficeAlignment.Center,
                                    ReportTextAlignment.Right => OfficeAlignment.Right,
                                    ReportTextAlignment.Justify => OfficeAlignment.Justify,
                                    _ => OfficeAlignment.Left
                                },
                                Font = PdfStandardFont.Helvetica,
                                FontSize = OfficeLength.Points(item.FontSize),
                                TextLeftInset = OfficeLength.Points(textLeftInset),
                                // The standard PDF face starts at .74 em. The default RDL baseline is .907 em.
                                TextTopInset = OfficeLength.Points(page.UseRdlTextMetrics && useStandardFonts ? .167 * item.FontSize : 0),
                                FitRightAlignedInk = item.IsFixedRightAlignedTitle || useSubstituteMetrics && (item.Appearance.Italic || item.IsFieldHeading),
                                TruncateWrappedLines = item.TruncateWrappedLines,
                                LineHeight = item.LineHeight is double lineHeight
                                    ? OfficeLength.Points(Math.Min(bounds.Height, lineHeight))
                                    : page.UseStandardFontMetrics
                                        ? OfficeLength.Points(Math.Min(bounds.Height, 1.2 * item.FontSize)) : null,
                            };
                            var run = TextRun(text, item.Bold, item);
                            if (useSubstituteMetrics) {
                                if (item.IsFieldHeading || item.ClipOverflow || item.FitSingleLineWidth) {
                                    run = FitComposedTextWidth(item, style, run, options, cancellationToken);
                                }
                                AdjustSubstituteMetrics(item, run.Text, style);
                            }
                            if (item.IsFixedRightAlignedTitle) {
                                FitFixedTitle(item, style, run, options, titleFitDiagnostics, ref remainingTitleFitWork, cancellationToken);
                            }
                            if (run.Text.Length == 0) continue;
                            var runs = item.StyledRuns is { } styled
                                ? styled.Where(part => part.Text.Length != 0)
                                    .Select(part => TextRun(part.Text, part.Bold, item, part.TextRgb))
                                : new[] { run };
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
    }

    private static PdfTextRun TextRun(string text, bool bold, PlacedReportText item, int? rgb = null) =>
        new(text, bold: bold, italic: item.Appearance.Italic, underline: item.Decoration.Underline,
            color: Color(rgb), linkUri: item.Hyperlink,
            linkContents: item.Hyperlink is not null ? item.ToolTip : null);

    private static PdfStandardFont FontFace(PlacedReportText item) =>
        (item.Bold, item.Appearance.Italic) switch {
            (true, true) => PdfStandardFont.HelveticaBoldOblique,
            (true, false) => PdfStandardFont.HelveticaBold,
            (false, true) => PdfStandardFont.HelveticaOblique,
            _ => PdfStandardFont.Helvetica
        };

    private static double GetLeftInset(double overhang, double width) =>
        overhang > 0D && overhang + .02 < width / 2 ? overhang + .02 : 0D;

    private static string FixedFieldText(string text, double width, Func<string, double> measure) {
        int newline = text.IndexOfAny(new[] { '\r', '\n' });
        if (newline >= 0) text = text.Substring(0, newline);
        if (width >= MinimumFixedFieldWidthRatio * measure(text)) return text;
        int[] starts = StringInfo.ParseCombiningCharacters(text);
        int first = 0;
        int last = starts.Length - 1;
        while (first < last) {
            int position = first + (last - first + 1) / 2;
            if (measure(text.Substring(0, starts[position])) <= width) {
                first = position;
            } else {
                last = position - 1;
            }
        }
        return starts.Length == 0 ? text : text.Substring(0, starts[first]);
    }

    private static PdfTextRun FitComposedTextWidth(PlacedReportText item, PdfCanvasTextBoxStyle style, PdfTextRun run,
        PdfCreateOptions options, CancellationToken cancellationToken) {
        // The wrapper measures spaces and words separately. Leave room for rounding after scaling.
        double width = item.Rectangle.Width - style.TextLeftInset.ToPoints() - .05;
        string? measuredText = null;
        PdfCanvasTextLineMeasurement? measuredLine = null;
        PdfCanvasTextLineMeasurement? Measure(string value) {
            if (value != measuredText) {
                measuredLine = style.MeasureLine(value == run.Text ? run : run.WithText(value), options, cancellationToken: cancellationToken);
                measuredText = value;
            }
            return measuredLine;
        }
        if (item.ClipOverflow) {
            string fitted = FixedFieldText(run.Text, width, value => Measure(value)?.Advance ?? 0D);
            if (fitted != run.Text) run = run.WithText(fitted);
        }

        var line = Measure(run.Text);
        if (line is not null && (item.IsFieldHeading || item.ClipOverflow || item.FitSingleLineWidth)) {
            FitWidth(run, line.Advance, width);
        }
        return run;
    }

    private static void AdjustSubstituteMetrics(PlacedReportText item, string text, PdfCanvasTextBoxStyle style) {
        var bounds = item.Rectangle;
        var face = FontFace(item);
        // Fixed wrapped text computes glyph clearance once its first line has been composed.
        double inset = item.TruncateWrappedLines ? 0D : PdfStandardFontMetrics.GetTopInkOverhang(text, face, item.FontSize);
        if (item.Decoration.Top != ReportLineStyle.None) {
            inset += (int)item.Decoration.Top - .25;
        }
        if (inset > .01 && inset < bounds.Height / 2) {
            // Move the baseline within the original clip to accommodate taller substitute glyphs.
            style.TextTopInset = OfficeLength.Points(inset + .02);
            style.LineHeight = OfficeLength.Points(Math.Min(bounds.Height - (inset + .02), 1.2 * item.FontSize));
        }
    }

    private static void FitWidth(PdfTextRun run, double advance, double width) {
        if (advance > width && width >= MinimumFixedFieldWidthRatio * advance) {
            PdfTextRunFluent.HorizontalTextScaling(run, 100 * width / advance);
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
            // A cross-tab grid puts adjacent cell borders on the same line.
            double inset = appearance.Frame && !appearance.HairlineFrame ? .5 : 0;
            var box = OfficeShape.Rectangle(bounds.Width - 2 * inset, bounds.Height - 2 * inset);
            box.FillColor = Color(appearance.BackgroundRgb ?? (appearance.Shadow ? 0xffffff : null));
            box.StrokeColor = appearance.Frame ? Color(appearance.BorderRgb ?? 0) : null;
            box.StrokeWidth = appearance.FrameWidth;
            canvas.Shape(box, OfficeLength.Points(bounds.Left + inset), OfficeLength.Points(bounds.Top + inset));
        }
        int borderRgb = appearance.BorderRgb ?? 0;
        DrawRule(canvas, bounds, bounds.Top, item.Decoration.Top, 1, borderRgb);
        DrawRule(canvas, bounds, bounds.Top + bounds.Height, item.Decoration.Bottom, -1, borderRgb);
    }

    private static OfficeColor? Color(int? rgb) =>
        rgb is int value ? OfficeColor.FromRgb((byte)(value >> 16), (byte)(value >> 8), (byte)value) : null;

    private static void PaintFilledBox(PdfPageCanvas canvas, PlacedReportFilledBox item) {
        var bounds = item.Rectangle;
        var shape = item.CornerRadius == 0
            ? OfficeShape.Rectangle(bounds.Width, bounds.Height)
            : OfficeShape.RoundedRectangle(bounds.Width, bounds.Height, item.CornerRadius);
        shape.FillColor = item.FillRgb is int fill ? Color(fill) : null;
        if (item.Stroke is { } stroke) {
            shape.StrokeColor = Color(stroke.Rgb);
            shape.StrokeWidth = stroke.Thickness;
        }
        canvas.Shape(shape, OfficeLength.Points(bounds.Left), OfficeLength.Points(bounds.Top));
    }

    private static void DrawRule(PdfPageCanvas canvas, ReportRectangle bounds, double top, ReportLineStyle rule, int inward, int rgb) {
        int lines = (int)rule;
        for (int i = 0; i < lines; i++) {
            PaintRule(canvas, bounds, top + (0.25 + i) * inward, 0.5, strokeRgb: rgb);
        }
    }

    private static void PaintRule(PdfPageCanvas canvas, ReportRectangle bounds, double top, double thickness, double height = 0,
        int strokeRgb = 0, OfficeStrokeDashStyle dashStyle = OfficeStrokeDashStyle.Solid) {
        var line = OfficeShape.Line(0, 0, bounds.Width, height);
        line.StrokeColor = Color(strokeRgb);
        line.StrokeWidth = thickness;
        line.StrokeDashStyle = dashStyle;
        line.StrokeLineCap = OfficeStrokeLineCap.Butt;
        canvas.Shape(line, OfficeLength.Points(bounds.Left), OfficeLength.Points(top));
    }

    private static double RuleHeight(ReportLineStyle rule) => rule == ReportLineStyle.None ? 0 : (int)rule - .5;
}
