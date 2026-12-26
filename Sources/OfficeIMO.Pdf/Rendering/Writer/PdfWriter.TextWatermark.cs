using System.Text;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    // Synthetic weight paints fill and stroke as one foreground before applying translucent watermark
    // opacity, so overlapping edges retain the same alpha: such a watermark is painted as a transparency group.
    private static bool UsesTextWatermarkGroup(PdfCreateOptions options, PdfTextWatermark? watermark, string? fontAlias) {
        if (watermark == null || watermark.Opacity <= 0D || watermark.Opacity >= 1D || string.IsNullOrEmpty(fontAlias)) return false;
        PdfStandardFont baseFont = ChooseNormal(watermark.Font);
        return BuildTextWatermarkRuns(watermark, options).Any(run => options.NeedsSyntheticBold(ResolvePageTextRunFont(run, baseFont)));
    }

    private static string CreateTextWatermarkGroup(IList<byte[]> objects, PdfCreateOptions options, string content,
        List<(string Name, int Id)> fonts, List<(string Name, int Id)> xObjects, List<(string Name, int Id)> graphicsStates,
        PdfPrintColorTransform? colorTransform, CancellationToken cancellationToken) {
        string foreground = content;
        if (colorTransform != null) {
            foreground = colorTransform.NormalizeGeneratedContent(foreground, cancellationToken);
        }
        byte[] bytes = PdfEncoding.Latin1GetBytes(foreground);
        // Color glyph images and translucent layers drawn inside the group use the page's resources.
        string dictionary = PdfTransparencyGroupDictionaryBuilder.BuildStreamDictionary(
            0D, 0D, options.PageWidth.ToPoints(), options.PageHeight.ToPoints(), bytes.Length,
            FilterPdfResources(foreground, fonts), FilterPdfResources(foreground, xObjects),
            FilterPdfResources(foreground, graphicsStates), Array.Empty<(string Name, int Id)>());
        int objectId = AddStreamObject(objects, dictionary, bytes);
        const string resourceName = "/WmText";
        xObjects.Add((resourceName, objectId));
        return resourceName;
    }

    private static void EnsureTextWatermarkFontResources(PdfTextWatermark watermark, PdfCreateOptions options, Func<PdfStandardFont, string, string> ensureFontResource) {
        PdfStandardFont baseFont = ChooseNormal(watermark.Font);
        PdfStandardFont normalFont = ChooseNormal(options.DefaultFont);
        System.Collections.Generic.IReadOnlyList<PdfTextRun> runs = BuildTextWatermarkRuns(watermark, options);
        foreach (PdfTextRun run in runs) {
            PdfStandardFont runFont = ResolvePageTextRunFont(run, baseFont);
            ensureFontResource(runFont, GetStandardFontResourceName(runFont, normalFont));
        }
    }

    private static void AppendTextWatermark(StringBuilder sb, PdfCreateOptions options, PdfTextWatermark watermark, string fontAlias, System.Collections.Generic.IReadOnlyDictionary<PdfStandardFont, string> fontResources, string? graphicsStateName) {
        PdfStandardFont baseFont = ChooseNormal(watermark.Font);
        System.Collections.Generic.IReadOnlyList<PdfTextRun> runs = BuildTextWatermarkRuns(watermark, options);
        double textWidth = MeasureTextWatermarkRuns(runs, baseFont, watermark.FontSize.ToPoints(), options);
        double angle = watermark.RotationAngle * System.Math.PI / 180D;
        double cos = System.Math.Cos(angle);
        double sin = System.Math.Sin(angle);
        double centerX = options.PageWidth.ToPoints() / 2D;
        double centerY = options.PageHeight.ToPoints() / 2D;
        double baselineDrop = watermark.FontSize.ToPoints() / 2D;
        double stretch = 1D;
        if (watermark.BoxWidth is double boxWidth && textWidth > 0D) {
            // The box is one em tall: the font's descent reaches its bottom edge and the internal leading leaves the top.
            if (!watermark.BoxOnPage.Across) centerX = (options.MarginLeft.ToPoints() + options.PageWidth.ToPoints() - options.MarginRight.ToPoints()) / 2D;
            if (!watermark.BoxOnPage.Down) centerY = (options.MarginBottom.ToPoints() + options.PageHeight.ToPoints() - options.MarginTop.ToPoints()) / 2D;
            baselineDrop -= watermark.FontSize.ToPoints() * (ResolveFontLineMetrics(GetTextWatermarkFont(watermark), null, options)?.LineBoxDescentRatio
                ?? GetDescenderForOptions(GetTextWatermarkFont(watermark), null, 1D, options));
            stretch = boxWidth / textWidth;
            textWidth = boxWidth;
        }
        double originX = centerX - cos * textWidth / 2D + sin * baselineDrop;
        double originY = centerY - sin * textWidth / 2D - cos * baselineDrop;

        var content = new ContentStreamBuilder(sb)
            .SaveState();
        if (!string.IsNullOrEmpty(graphicsStateName)) {
            content.GraphicsState(graphicsStateName!);
        }

        content
            .BeginText()
            .Font(fontAlias, watermark.FontSize.ToPoints(), options.NeedsSyntheticOblique(baseFont), syntheticBold: options.NeedsSyntheticBold(baseFont))
            .FillColor(watermark.Color)
            .TextMatrix(cos * stretch, sin * stretch, -sin, cos, originX, originY);
        // Keep logical replacement inside the text object so redaction of the
        // watermark removes the visible glyphs and their extraction text together.
        sb.Append("/Span << /ActualText ").Append(PdfSyntaxEscaper.TextString(watermark.Text)).Append(" >> BDC\n");
        foreach (PdfTextRun run in runs) {
            string text = run.Text ?? string.Empty;
            if (text.Length == 0) {
                continue;
            }

            PdfStandardFont runFont = ResolvePageTextRunFont(run, baseFont);
            string runFontResource = ResolvePageTextFontResource(fontResources, runFont);
            double runFontSize = run.FontSize?.ToPoints() ?? watermark.FontSize.ToPoints();
            content
                .Font(runFontResource, runFontSize, options.NeedsSyntheticOblique(runFont), syntheticBold: options.NeedsSyntheticBold(runFont))
                .ShowText(EncodeTextShowCommand(text, runFont, options), runFontSize, suppressActualText: true);
        }

        sb.Append("EMC\n");
        content.EndText();
        content.RestoreState();
    }

    private static System.Collections.Generic.IReadOnlyList<PdfTextRun> BuildTextWatermarkRuns(PdfTextWatermark watermark, PdfCreateOptions options) {
        PdfStandardFont baseFont = ChooseNormal(watermark.Font);
        var run = new PdfTextRun(
            watermark.Text,
            bold: watermark.Bold,
            underline: false,
            color: watermark.Color,
            italic: watermark.Italic,
            strikethrough: false,
            fontSize: watermark.FontSize,
            standardFont: baseFont);
        return NormalizeFallbackRuns(new[] { run }, baseFont, options);
    }

    private static double MeasureTextWatermarkRuns(System.Collections.Generic.IReadOnlyList<PdfTextRun> runs, PdfStandardFont baseFont, double fontSize, PdfCreateOptions options) {
        double width = 0D;
        foreach (PdfTextRun run in runs) {
            width += MeasureRichText(run.Text ?? string.Empty, ResolvePageTextRunFont(run, baseFont), run.FontSize?.ToPoints() ?? fontSize, run.Baseline, options);
        }

        return width;
    }

    private static PdfStandardFont GetTextWatermarkFont(PdfTextWatermark watermark) {
        PdfStandardFont normal = ChooseNormal(watermark.Font);
        if (watermark.Bold && watermark.Italic) {
            return ChooseBoldItalic(normal);
        }

        if (watermark.Bold) {
            return ChooseBold(normal);
        }

        if (watermark.Italic) {
            return ChooseItalic(normal);
        }

        return normal;
    }

}
