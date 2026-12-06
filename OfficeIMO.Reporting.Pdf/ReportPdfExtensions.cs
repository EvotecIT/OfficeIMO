using System.Diagnostics;
using System.Globalization;
using OfficeIMO.Pdf;
using OfficeIMO.Drawing;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Pdf;

/// <summary>Writes prepared report pages and page images through the OfficeIMO PDF engine.</summary>
public static partial class ReportPdfExtensions {
    private const double MinimumFixedFieldWidthRatio = .90;

    /// <summary>Writes prepared pages to a caller-owned stream, leaving it open.</summary>
    public static void SaveAsPdf(this ReportResult report, Stream destination, CancellationToken cancellationToken = default) =>
        _ = report.SaveAsPdf(destination, OfficeConversionLossPolicy.Block, cancellationToken);

    /// <summary>Writes prepared pages to a file and replaces an existing destination only after a successful export.</summary>
    public static void SaveAsPdf(this ReportResult report, string path, CancellationToken cancellationToken = default) =>
        _ = report.SaveAsPdf(path, OfficeConversionLossPolicy.Block, cancellationToken);

    /// <summary>Writes prepared pages and returns PDF layout diagnostics. Allow permits fitting qualified fixed titles within their authored boxes.</summary>
    public static OfficeConversionReport SaveAsPdf(this ReportResult report, Stream destination,
        OfficeConversionLossPolicy lossPolicy, CancellationToken cancellationToken) =>
        WritePdf(report, destination, null, Array.Empty<PdfEmbeddedFontFamily>(), lossPolicy, cancellationToken);

    /// <summary>Writes prepared pages with the specified loss policy and replaces the destination after a successful export.</summary>
    public static OfficeConversionReport SaveAsPdf(this ReportResult report, string path,
        OfficeConversionLossPolicy lossPolicy, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(report);
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        string destination = Path.GetFullPath(path);
        OfficeConversionReport? conversion = null;
        report.WriteFile(destination, ReportOutputs.Pdf, stream => conversion = WritePdf(report, stream, destination,
            Array.Empty<PdfEmbeddedFontFamily>(), lossPolicy, cancellationToken), cancellationToken);
        return conversion!;
    }

    /// <summary>Writes prepared pages with caller-supplied faces that match the report's authored families.</summary>
    /// <remarks>Registered faces use strict PDF layout checks. Other families use the normal report PDF defaults.</remarks>
    internal static void SaveAsPdfWithFonts(this ReportResult report, Stream destination,
        IReadOnlyCollection<PdfEmbeddedFontFamily> fontFamilies, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(fontFamilies);
        _ = WritePdf(report, destination, null, fontFamilies, OfficeConversionLossPolicy.Block, cancellationToken);
    }

    private static OfficeConversionReport WritePdf(ReportResult report, Stream destination, string? path,
        IReadOnlyCollection<PdfEmbeddedFontFamily> fontFamilies, OfficeConversionLossPolicy lossPolicy, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(report);
        ArgumentNullException.ThrowIfNull(destination);
        if (lossPolicy is not (OfficeConversionLossPolicy.Block or OfficeConversionLossPolicy.Allow)) {
            throw new ArgumentOutOfRangeException(nameof(lossPolicy));
        }
        report.Require(ReportOutputs.Pdf);
        var timer = Stopwatch.StartNew();
        var titleFitDiagnostics = lossPolicy == OfficeConversionLossPolicy.Allow ? new List<OfficeDiagnostic>() : null;
        using var pdf = CreateDocument(report.Pages, fontFamilies, UsesStandardFonts(report), cancellationToken, titleFitDiagnostics, report.WorkLimit);
        pdf.Save(destination, cancellationToken: cancellationToken);
        return new OfficeConversionReport("Prepared report", "PDF", path, report.PageCount, timer.Elapsed, titleFitDiagnostics);
    }

    private static bool UsesStandardFonts(ReportResult report) => report.Pages.Any(page => page.UseStandardFontMetrics);

    private static PdfDocument CreateDocument(IReadOnlyList<ReportPage> pages,
        IReadOnlyCollection<PdfEmbeddedFontFamily> fontFamilies, bool useStandardFonts, CancellationToken cancellationToken,
        List<OfficeDiagnostic>? titleFitDiagnostics = null, long remainingTitleFitWork = 0) {
        cancellationToken.ThrowIfCancellationRequested();
        var options = new PdfCreateOptions();
        if (useStandardFonts) options.EmbedDefaultFonts = false;
        foreach (var family in fontFamilies) options.RegisterNamedFontFamily(family);
        var measureNamedPaint = fontFamilies.Count != 0
            ? PdfWriter.CreateDrawingTextPaintMeasure(options, cancellationToken)
            : null;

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
                                    linkUri: image.Hyperlink, linkContents: image.ToolTip, alternativeText: image.ToolTip);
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
                            string? authoredFamily = item.Appearance.FontFamily;
                            bool useNamedFont = options.HasNamedFontFamily(authoredFamily);
                            bool useSubstituteMetrics = page.UseStandardFontMetrics && !useNamedFont;
                            string positionedText = item.WrappedText ?? item.Value;
                            OfficeFontStyle fontStyle = (item.Bold ? OfficeFontStyle.Bold : OfficeFontStyle.Regular)
                                | (item.Appearance.Italic ? OfficeFontStyle.Italic : OfficeFontStyle.Regular);
                            var namedPaint = useNamedFont && measureNamedPaint is not null
                                ? measureNamedPaint(positionedText, item.FontSize, authoredFamily, fontStyle)
                                : default;
                            double textLeftInset = 0D;
                            if (item.Alignment == ReportTextAlignment.Left) {
                                if (useNamedFont) {
                                    textLeftInset = GetLeftInset(-namedPaint.Left, bounds.Width);
                                } else if (useSubstituteMetrics) {
                                    textLeftInset = GetLeftInset(PdfWriter.GetStandardTextLeftInset(positionedText, FontFace(item),
                                        item.FontSize), bounds.Width);
                                }
                            }
                            string text = item.ClipOverflow && !useNamedFont && !useSubstituteMetrics
                                ? FixedFieldText(positionedText, bounds.Width - textLeftInset - .02,
                                    value => PdfWriter.GetStandardTextAdvance(value, FontFace(item), item.FontSize))
                                : positionedText;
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
                                    ReportTextAlignment.Justify => OfficeAlignment.Justify,
                                    _ => OfficeAlignment.Left
                                },
                                Font = PdfStandardFont.Helvetica,
                                FontSize = OfficeLength.Points(item.FontSize),
                                TextLeftInset = textLeftInset,
                                FitRightAlignedInk = item.IsFixedRightAlignedTitle || useSubstituteMetrics && item.Appearance.Italic,
                                TruncateWrappedLines = item.TruncateWrappedLines,
                                LineHeight = item.LineHeight is double lineHeight
                                    ? OfficeLength.Points(Math.Min(bounds.Height, lineHeight))
                                    : page.UseStandardFontMetrics
                                        ? OfficeLength.Points(Math.Min(bounds.Height, 1.2 * item.FontSize)) : null,
                            };
                            var run = TextRun(text, item.Bold, item, useNamedFont ? authoredFamily : null);
                            if (useSubstituteMetrics) {
                                if (item.IsFieldHeading || item.ClipOverflow || item.FitSingleLineWidth) {
                                    run = FitComposedTextWidth(item, style, run, options, cancellationToken, out _);
                                }
                                AdjustSubstituteMetrics(item, run.Text, style);
                            }
                            if (item.TruncateWrappedLines) {
                                run = PdfWriter.OmitUnencodableCanvasOverflow(run, bounds.Width, bounds.Height, style, options, cancellationToken);
                            }
                            if (useNamedFont && page.UseStandardFontMetrics) {
                                run = FitNamedText(item, style, run, namedPaint.Top, namedPaint.Bottom, options, cancellationToken);
                            }
                            if (item.IsFixedRightAlignedTitle) {
                                FitFixedTitle(item, style, run, options, titleFitDiagnostics, ref remainingTitleFitWork, cancellationToken);
                            }
                            if (run.Text.Length == 0) continue;
                            var runs = item.StyledRuns is { } styled
                                ? styled.Where(part => part.Text.Length != 0)
                                    .Select(part => TextRun(part.Text, part.Bold, item, useNamedFont ? authoredFamily : null, part.TextRgb))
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

    private static PdfTextRun TextRun(string text, bool bold, PlacedReportText item, string? fontFamily, int? rgb = null) {
        if (item.Hyperlink is { } target) {
            return new PdfTextRun(text, bold: bold, italic: item.Appearance.Italic, underline: item.Decoration.Underline,
                color: Color(rgb), fontFamily: fontFamily, linkUri: target, linkContents: item.ToolTip);
        }
        var run = (bold, item.Appearance.Italic) switch {
            (true, true) => PdfTextRun.BoldItalic(text),
            (true, false) => PdfTextRun.Bolded(text),
            (false, true) => PdfTextRun.Italicized(text),
            _ => PdfTextRun.Normal(text)
        };
        if (fontFamily is not null) run.SetFontFamily(fontFamily);
        if (Color(rgb) is { } color) run.SetColor(color);
        if (item.Decoration.Underline) run.SetUnderline();
        return run;
    }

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

    private static PdfTextRun FitNamedText(PlacedReportText item, PdfCanvasTextBoxStyle style, PdfTextRun run,
        double inkTop, double inkBottom,
        PdfCreateOptions options, CancellationToken cancellationToken) {
        var bounds = item.Rectangle;
        run = FitComposedTextWidth(item, style, run, options, cancellationToken, out var line);
        if (line is not null && line.Height > bounds.Height + .01) {
            // Tight native boxes can hold the ink even when the font's nominal line box is taller.
            double minBaseline = Math.Max(0D, -inkTop + .02);
            double maxBaseline = bounds.Height - inkBottom - .02;
            double baseline = maxBaseline >= 0D
                ? Math.Min(maxBaseline, Math.Max(minBaseline, line.BaselineOffset))
                : line.BaselineOffset;
            style.LineSpacing = PdfLineSpacing.Exact(OfficeLength.Points(bounds.Height))
                .WithFixedLineBoxBaseline(baseline);
        }
        return run;
    }

    private static PdfTextRun FitComposedTextWidth(PlacedReportText item, PdfCanvasTextBoxStyle style, PdfTextRun run,
        PdfCreateOptions options, CancellationToken cancellationToken, out PdfWriter.UnwrappedCanvasLine? line) {
        // The wrapper measures spaces and words separately. Leave room for rounding after scaling.
        double width = item.Rectangle.Width - style.TextLeftInset - .05;
        string? measuredText = null;
        PdfWriter.UnwrappedCanvasLine? measuredLine = null;
        PdfWriter.UnwrappedCanvasLine? Measure(string value) {
            if (value != measuredText) {
                measuredLine = PdfWriter.MeasureUnwrappedCanvasLine(value == run.Text ? run : run.WithText(value), style, options, cancellationToken);
                measuredText = value;
            }
            return measuredLine;
        }
        if (item.ClipOverflow) {
            string fitted = FixedFieldText(run.Text, width, value => Measure(value)?.Advance ?? 0D);
            if (fitted != run.Text) run = run.WithText(fitted);
        }

        line = Measure(run.Text);
        if (line is not null && (item.IsFieldHeading || item.ClipOverflow || item.FitSingleLineWidth)) {
            FitWidth(run, line.Advance, width);
        }
        return run;
    }

    private static void AdjustSubstituteMetrics(PlacedReportText item, string text, PdfCanvasTextBoxStyle style) {
        var bounds = item.Rectangle;
        var face = FontFace(item);
        // Fixed wrapped text computes glyph clearance once its first line has been composed.
        double inset = item.TruncateWrappedLines ? 0D : PdfWriter.GetStandardTextTopInset(text, face, item.FontSize);
        if (item.Decoration.Top != ReportLineStyle.None) {
            inset += (int)item.Decoration.Top - .25;
        }
        if (inset > .01 && inset < bounds.Height / 2) {
            // Move the baseline within the original clip to accommodate taller substitute glyphs.
            style.TextTopInset = inset + .02;
            style.LineHeight = OfficeLength.Points(Math.Min(bounds.Height - style.TextTopInset, 1.2 * item.FontSize));
        }
    }

    private static void FitWidth(PdfTextRun run, double advance, double width) {
        if (advance > width && width >= MinimumFixedFieldWidthRatio * advance) {
            run.SetHorizontalTextScaling(100 * width / advance);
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
