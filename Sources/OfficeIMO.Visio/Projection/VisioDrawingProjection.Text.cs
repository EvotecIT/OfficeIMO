using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Visio;

internal sealed partial class VisioDrawingProjection {
    private void ProjectText(OfficeDrawing drawing, string text, VisioTextStyle? style, VisioRichTextProjection? rich,
        double x, double y, double width, double height, double angle, double defaultSize, string location) {
        if (width <= 0 || double.IsNaN(width) || double.IsNaN(height) || double.IsInfinity(width) || double.IsInfinity(height)) {
            _report.Add("VISIO_DRAWING_TEXT_FRAME", "Text is omitted because its cached content frame is empty or invalid.", OfficeConversionLossKind.Omission, location);
            return;
        }
        if (text.Length > OfficeTextLayoutEngine.MaximumLayoutTextCharacters) {
            _report.Add("VISIO_DRAWING_TEXT_LIMIT", "Text exceeds the shared drawing layout character limit.", OfficeConversionLossKind.Omission, location);
            return;
        }
        // Margins can leave no height at all; the text then overflows from there too.
        double layoutHeight = Math.Max(height, 0.01D);
        (OfficeDrawing local, OfficeRichTextBlockLayout layout) = LayoutText(drawing, text, style, rich, width, layoutHeight, defaultSize);
        double frameHeight = layoutHeight;
        // Visio text overflows its block vertically instead of disappearing. Measure all of it, then grow the
        // frame from its aligned edge to that height, with a few more steps for glyphs painted outside their lines.
        if (layout.Clipped) {
            frameHeight = Math.Max(layoutHeight, LayoutText(drawing, text, style, rich, width, UnlimitedTextHeight, defaultSize).Layout.Height + 0.01D);
            (local, layout) = LayoutText(drawing, text, style, rich, width, frameHeight, defaultSize);
            for (int attempt = 0; layout.Clipped && attempt < 3; attempt++) {
                frameHeight *= 1.5D;
                (local, layout) = LayoutText(drawing, text, style, rich, width, frameHeight, defaultSize);
            }
        }
        if (layout.Clipped)
            _report.Add("VISIO_DRAWING_TEXT_CLIPPED", "The shared fitted text layout cannot retain all content inside the cached frame with these font resources.", OfficeConversionLossKind.Omission, location);
        OfficeTextVerticalAlignment anchor = VisioDrawingTextAlignment.ToOfficeTextVerticalAlignment(style?.VerticalAlignment);
        double top = anchor == OfficeTextVerticalAlignment.Top ? -height / 2D
            : anchor == OfficeTextVerticalAlignment.Bottom ? height / 2D - frameHeight : -frameHeight / 2D;
        OfficeTransform placement = OfficeTransform.Translate(-width / 2D, top)
            .Then(OfficeTransform.RotateDegrees(-angle * 180D / Math.PI)).Then(OfficeTransform.Translate(x, y));
        if (style?.BackgroundColor is OfficeColor background && background.A > 0) {
            // Visio paints the background behind the lines, not behind the whole text block.
            OfficeTextBlockBackgroundBounds bounds = VisioRichTextLayout.Background(layout, style, width / 2D, frameHeight / 2D, width, frameHeight);
            if (bounds.Width > 0D && bounds.Height > 0D) {
                double opacity = 1D - Math.Max(0, Math.Min(100, style.BackgroundTransparency ?? 0)) / 100D;
                OfficeShape backing = OfficeShape.Rectangle(bounds.Width, bounds.Height);
                backing.FillColor = OfficeColor.FromRgba(background.R, background.G, background.B, (byte)Math.Round(background.A * opacity));
                var behind = new OfficeDrawing(bounds.Width, bounds.Height);
                behind.AddShape(backing, 0, 0);
                drawing.AddEffectDrawing(behind, OfficeTransform.Translate(bounds.Left, bounds.Top).Then(placement));
            }
        }
        drawing.AddEffectDrawing(local, placement);
        _report.Add("VISIO_DRAWING_TEXT_LAYOUT", "Supported cached text runs and paragraphs use shared font fitting and frame clipping; native fitting, exact font placement, and advanced typography are not qualified.", OfficeConversionLossKind.Approximation, location);
    }

    private const double UnlimitedTextHeight = 1e9D;

    private (OfficeDrawing Local, OfficeRichTextBlockLayout Layout) LayoutText(OfficeDrawing drawing, string text, VisioTextStyle? style,
        VisioRichTextProjection? rich, double width, double height, double defaultSize) {
        var local = new OfficeDrawing(width, height);
        local.Fonts.AddRange(drawing.Fonts);
        local.TextShapingProvider = drawing.TextShapingProvider;
        local.TextShapingLanguage = drawing.TextShapingLanguage;
        OfficeTextVerticalAlignment vertical = VisioDrawingTextAlignment.ToOfficeTextVerticalAlignment(style?.VerticalAlignment);
        if (rich != null) local.AddRichTextParagraphsCore(rich.Paragraphs, 0, 0, width, height, vertical, true, null, shrinkToFit: false);
        else {
            text = VisioRichTextProjection.WithoutFinalBreak(text);
            string display = style?.SmallCaps == true || style?.Capitalization == VisioTextCapitalization.AllCaps
                ? OfficeTextCaseTransformer.Apply(text, OfficeTextCase.Uppercase, CultureInfo.InvariantCulture)
                : style?.Capitalization == VisioTextCapitalization.InitialCaps
                    ? OfficeTextCaseTransformer.Apply(text, OfficeTextCase.Capitalize, CultureInfo.InvariantCulture) : text;
            var run = new OfficeRichTextRun(display, OfficeLength.Points(style?.FontSizePoints ?? defaultSize), style?.Color ?? OfficeColor.FromRgb(17, 24, 39),
                style?.Bold == true, style?.Italic == true, style?.Underline == true, style?.FontFamily ?? "Arial",
                style?.Strikethrough == true, underlineStyle: style?.UnderlineStyle ?? OfficeTextDecorationStyle.None,
                strikethroughStyle: style?.StrikethroughStyle ?? OfficeTextDecorationStyle.None,
                baseline: style?.Baseline ?? OfficeTextBaseline.Normal);
            local.AddRichTextParagraphsCore(new[] { VisioRichTextLayout.WithLineRules(new OfficeRichTextParagraph(new[] { run },
                VisioDrawingTextAlignment.ToOfficeAlignment(style?.HorizontalAlignment))) }, 0, 0, width, height, vertical, true, null, shrinkToFit: false);
        }
        OfficeDrawingRichText positioned = local.Elements.OfType<OfficeDrawingRichText>().Single();
        OfficeDrawingTextMetrics? metrics = _options.LayoutMetrics;
        OfficeRichTextBlockLayout layout;
        if (metrics != null) layout = OfficeDrawingTextLayout.Create(positioned, width, height,
            metrics.MeasureText, measurePaint: metrics.MeasurePaintBounds);
        else {
            OfficeRasterCanvas rasterMetrics = OfficeDrawingTextLayout.CreateMetrics(local, _token);
            layout = OfficeDrawingTextLayout.Create(positioned, width, height,
                rasterMetrics.MeasureText, measurePaint: rasterMetrics.MeasureTextPaintBounds);
        }
        return (local, layout);
    }
}
