using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private static System.Collections.Generic.IReadOnlyList<PdfTextRun> StripRunLinksWhenCellLinked(System.Collections.Generic.IReadOnlyList<PdfTextRun> runs, string? linkUri, string? linkDestinationName) {
        if (!HasCellLinkTarget(linkUri, linkDestinationName) || !runs.Any(run => run.LinkUri != null || run.LinkDestinationName != null)) {
            return runs;
        }

        var stripped = new System.Collections.Generic.List<PdfTextRun>(runs.Count);
        foreach (PdfTextRun run in runs) {
            stripped.Add(new PdfTextRun(
                run.Text,
                run.Bold,
                run.Underline,
                run.Color,
                run.Italic,
                run.Strikethrough,
                run.FontSize,
                run.StandardFont,
                baseline: run.Baseline,
                tabLeader: run.TabLeader,
                tabAlignment: run.TabAlignment,
                backgroundColor: run.BackgroundColor,
                fontFamily: run.FontFamily,
                underlineStyle: run.UnderlineStyle,
                strikethroughStyle: run.StrikethroughStyle,
                decorationColor: run.DecorationColor)
                .WithSpacingFrom(run).WithFeatureSettings(run.FeatureSettings)
                .WithTextDirection(run.TextDirection));
        }

        return stripped;
    }

    private static bool HasCellLinkTarget(string? linkUri, string? linkDestinationName) =>
        !string.IsNullOrEmpty(linkUri) || !string.IsNullOrEmpty(linkDestinationName);

    private static double GetParagraphLeading(PdfParagraphStyle? style, double fontSize) {
        if (style?.LayoutLineSpacing != null) return style.LayoutLineSpacing.GetAdvance(fontSize);
        double multiplier = style?.LineHeight ?? 1.4;
        if (multiplier <= 0 || double.IsNaN(multiplier) || double.IsInfinity(multiplier)) {
            throw new ArgumentException("Paragraph line height must be a positive finite value.");
        }

        return fontSize * multiplier;
    }

    private static double GetParagraphSpacingBefore(PdfParagraphStyle? style) {
        double spacingBefore = style?.SpacingBefore.GetValueOrDefault().ToPoints() ?? 0;
        if (spacingBefore < 0 || double.IsNaN(spacingBefore) || double.IsInfinity(spacingBefore)) {
            throw new ArgumentException("Paragraph spacing before must be a non-negative finite value.");
        }

        return spacingBefore;
    }

    /// <summary>The space after a paragraph that states none, for converters that move it onto the frame around the paragraph.</summary>
    internal static double GetAutomaticParagraphSpacingAfter(PdfParagraphStyle style, PdfCreateOptions options) =>
        GetParagraphSpacingAfter(null, GetParagraphLeading(style, (style.FontSize ?? options.DefaultFontSize).ToPoints()));

    private static double GetParagraphSpacingAfter(PdfParagraphStyle? style, double leading) {
        double spacingAfter = style?.SpacingAfter?.ToPoints() ?? leading * 0.3;
        if (spacingAfter < 0 || double.IsNaN(spacingAfter) || double.IsInfinity(spacingAfter)) {
            throw new ArgumentException("Paragraph spacing after must be a non-negative finite value.");
        }

        return spacingAfter;
    }

    private static double GetParagraphTabStopWidth(PdfParagraphStyle? style) {
        double tabStopWidth = style?.DefaultTabStopWidth?.ToPoints() ?? DefaultParagraphTabStopWidth;
        if (tabStopWidth <= 0 || double.IsNaN(tabStopWidth) || double.IsInfinity(tabStopWidth)) {
            throw new ArgumentException("Paragraph default tab stop width must be a positive finite value.");
        }

        return tabStopWidth;
    }

    /// <summary>
    /// The paragraph's stops from the start of its text. A start indent that was narrowed to fit the frame moves the text
    /// but not the stops, except the one at the indent itself. A hanging indent is a stop too, as in Word, so text after a
    /// typed number or label starts where the wrapped lines do.
    /// </summary>
    private static PdfTabStop[]? GetParagraphTabStops(PdfParagraphStyle? style, double frameWidth) {
        if (style == null) return null;
        bool addsHangingStop = style.FirstLineIndent.ToPoints() < 0D &&
            !style.TabStops.Any(tabStop => tabStop.Alignment != PdfTabAlignment.Bar && !tabStop.IsFrameRightRelative && tabStop.Position.ToPoints() == 0D);
        if (style.TabStops.Count == 0) return addsHangingStop ? new[] { new PdfTabStop(global::OfficeIMO.OfficeLength.Zero) { IsHangingIndent = true } } : null;
        IEnumerable<PdfTabStop> stops = addsHangingStop
            ? style.TabStops.Concat(new[] { new PdfTabStop(global::OfficeIMO.OfficeLength.Zero) { IsHangingIndent = true } }) : style.TabStops;
        double narrowed = style.FitIndentsToFrame ? style.IndentStart.ToPoints() - GetLeftToRightTextFrame(style, 0D, frameWidth).X : 0D;
        if (narrowed <= 0.001D) return stops.ToArray();
        return stops.Select(tabStop => {
            PdfTabStop stop = tabStop.Clone();
            double position = stop.Position.ToPoints();
            if (position != 0D && !stop.IsFrameRightRelative) stop.Position = global::OfficeIMO.OfficeLength.Points(position + narrowed);
            return stop;
        }).ToArray();
    }

    private static PdfHeadingStyle? ResolveHeadingStyle(HeadingBlock block, PdfCreateOptions options) {
        return block.Style ?? options.DefaultHeadingStylesSnapshot?.GetSnapshot(block.Level);
    }

    private static double GetHeadingFontSize(HeadingBlock block, PdfHeadingStyle? style) {
        return style?.GetFontSize(block.Level) ?? PdfHeadingStyle.GetDefaultFontSize(block.Level);
    }

    private static double GetHeadingLeading(PdfHeadingStyle? style, double fontSize) {
        return style?.GetLeading(fontSize) ?? fontSize * 1.25D;
    }

    private static double GetHeadingSpacingAfter(PdfHeadingStyle? style, double leading) {
        return style?.GetSpacingAfter(leading) ?? leading * 0.25D;
    }

    private static bool GetHeadingBold(PdfHeadingStyle? style) {
        return style?.Bold ?? true;
    }

    private static PdfStandardFont GetHeadingFont(PdfCreateOptions options, PdfHeadingStyle? style) {
        var normalFont = ChooseNormal(style?.Font ?? options.DefaultFont);
        return GetHeadingBold(style) ? ChooseBold(normalFont) : normalFont;
    }

    private static System.Collections.Generic.IReadOnlyList<PdfTextRun> CreateHeadingTextRuns(HeadingBlock heading, PdfHeadingStyle? style, global::OfficeIMO.OfficeColor? color) =>
        heading.Runs ?? System.Array.AsReadOnly(new[] {
            new PdfTextRun(
                heading.Text,
                bold: GetHeadingBold(style),
                color: color,
                standardFont: style?.Font,
                fontFamily: style?.FontFamily)
        });

    private static string GetHeadingFontResource(PdfHeadingStyle? style) {
        return GetHeadingBold(style) ? "F2" : "F1";
    }

    // A list's own style overrides the document default field by field: values it leaves unset, such as
    // the theme's marker colour, still come from the default list style.
    private static PdfListStyle? ResolveListStyle(PdfListBlock block, PdfCreateOptions options) {
        PdfListStyle? defaults = options.DefaultListStyleSnapshot;
        if (block.Style == null || defaults == null) return block.Style ?? defaults;
        PdfListStyle style = block.Style.Clone();
        style.FontSize ??= defaults.FontSize;
        style.InheritLineSpacing(defaults);
        style.MarkerGap ??= defaults.MarkerGap;
        style.MarkerWidth ??= defaults.MarkerWidth;
        style.SpacingAfter ??= defaults.SpacingAfter;
        style.ItemSpacing ??= defaults.ItemSpacing;
        style.Color ??= defaults.Color;
        style.MarkerColor ??= defaults.MarkerColor;
        style.MarkerAlignment ??= defaults.MarkerAlignment;
        if (style.MarkerFont == null && style.MarkerFontFamily == null) {
            style.MarkerFont = defaults.MarkerFont;
            style.MarkerFontFamily = defaults.MarkerFontFamily;
        }
        style.MarkerFontSize ??= defaults.MarkerFontSize;
        style.MarkerFeatureSettings ??= defaults.MarkerFeatureSettings;
        return style;
    }

    private static double GetListFontSize(PdfListStyle? style, double defaultFontSize) {
        return style?.GetFontSize(defaultFontSize) ?? defaultFontSize;
    }

    private static double GetListLeading(PdfListStyle? style, double fontSize) {
        return style?.GetLeading(fontSize) ?? fontSize * 1.4D;
    }

    private static double GetListMarkerGap(PdfListStyle? style, double defaultGap) {
        return style?.GetMarkerGap(defaultGap) ?? defaultGap;
    }

    private static double GetListMarkerWidth(PdfListStyle? style, double estimatedWidth) {
        if (style?.MarkerAlignsAtIndent == true) {
            estimatedWidth *= style.MarkerAlignment switch {
                OfficeAlignment.Right => 0D,
                OfficeAlignment.Center => 0.5D,
                _ => 1D
            };
        }
        return Math.Max(estimatedWidth, ((style?.MarkerWidth)?.ToPoints()) ?? estimatedWidth);
    }

    private static double GetListMarkerFontSize(PdfListStyle? style, double listFontSize) {
        return ((style?.MarkerFontSize)?.ToPoints()) ?? listFontSize;
    }

    private static PdfStandardFont GetListMarkerFont(PdfListStyle? style, PdfStandardFont defaultFont) {
        PdfStandardFont normalFont = ChooseNormal(style?.MarkerFont ?? defaultFont);
        if (style?.MarkerBold == true && style.MarkerItalic) {
            return ChooseBoldItalic(normalFont);
        }

        if (style?.MarkerBold == true) {
            return ChooseBold(normalFont);
        }

        if (style?.MarkerItalic == true) {
            return ChooseItalic(normalFont);
        }

        return normalFont;
    }

    private static PdfNamedFontFace? GetListMarkerNamedFont(PdfListStyle? style, PdfCreateOptions options) {
        if (style == null ||
            !options.TryResolveNamedFontFace(style.MarkerFontFamily, style.MarkerBold, style.MarkerItalic, out PdfNamedFontFace namedFont)) {
            return null;
        }

        return namedFont;
    }

    private static OfficeAlignment GetBulletMarkerAlign(PdfListStyle? style) {
        return style?.MarkerAlignment ?? OfficeAlignment.Left;
    }

    private static OfficeAlignment GetNumberedMarkerAlign(PdfListStyle? style) {
        return style?.MarkerAlignment ?? OfficeAlignment.Right;
    }

    private static double GetListItemSpacing(PdfListStyle? style, double leading) {
        return style?.GetItemSpacing(leading) ?? leading * 0.15D;
    }


    private static PdfHorizontalRuleStyle ResolveHorizontalRuleStyle(HorizontalRuleBlock block, PdfCreateOptions options) {
        return block.Style ?? options.DefaultHorizontalRuleStyleSnapshot ?? new PdfHorizontalRuleStyle();
    }

    private static PdfImageStyle MirrorAlignment(PdfImageStyle style) {
        OfficeAlignment alignment = PdfDocument.MirrorLogical(style.LogicalAlignment);
        if (alignment == style.LogicalAlignment) return style;
        PdfImageStyle mirrored = style.Clone();
        mirrored.Alignment = alignment;
        return mirrored;
    }

    private static PdfDrawingStyle MirrorAlignment(PdfDrawingStyle style) {
        OfficeAlignment alignment = PdfDocument.MirrorLogical(style.LogicalAlignment);
        if (alignment == style.LogicalAlignment) return style;
        PdfDrawingStyle mirrored = style.Clone();
        mirrored.Alignment = alignment;
        return mirrored;
    }

    private static PdfImageStyle ResolveImageStyle(ImageBlock block, PdfCreateOptions options) {
        PdfImageStyle style = block.Style ?? options.DefaultImageStyleSnapshot ?? new PdfImageStyle();
        return block.IsRightToLeft ? MirrorAlignment(style) : style;
    }

    private static PdfDrawingStyle ResolveDrawingStyle(ShapeBlock block, PdfCreateOptions options) {
        PdfDrawingStyle style = block.Style ?? options.DefaultDrawingStyleSnapshot ?? new PdfDrawingStyle();
        return block.IsRightToLeft ? MirrorAlignment(style) : style;
    }

    private static PdfDrawingStyle ResolveDrawingStyle(DrawingBlock block, PdfCreateOptions options) {
        PdfDrawingStyle style = block.Style ?? options.DefaultDrawingStyleSnapshot ?? new PdfDrawingStyle();
        return block.IsRightToLeft ? MirrorAlignment(style) : style;
    }

    private static (double X, double Width, double FirstLineX, double FirstLineWidth) GetParagraphTextFrame(PdfParagraphStyle? style, double x, double width) {
        var frame = GetLeftToRightTextFrame(style, x, width);
        if (style?.IndentsFromRight != true) return frame;
        double right = 2D * x + width;
        return (right - frame.X - frame.Width, frame.Width, right - frame.FirstLineX - frame.FirstLineWidth, frame.FirstLineWidth);
    }

    private static (double X, double Width, double FirstLineX, double FirstLineWidth) GetLeftToRightTextFrame(PdfParagraphStyle? style, double x, double width) {
        double leftIndent = style?.IndentStart.ToPoints() ?? 0;
        double rightIndent = style?.IndentEnd.ToPoints() ?? 0;
        double firstLineIndent = style?.FirstLineIndent.ToPoints() ?? 0;
        if (double.IsNaN(leftIndent) || double.IsInfinity(leftIndent)) {
            throw new ArgumentException("Paragraph left indent must be a finite value.");
        }

        if (double.IsNaN(rightIndent) || double.IsInfinity(rightIndent)) {
            throw new ArgumentException("Paragraph right indent must be a finite value.");
        }

        if (double.IsNaN(firstLineIndent) || double.IsInfinity(firstLineIndent)) {
            throw new ArgumentException("Paragraph first line indent must be a finite value.");
        }

        if (style?.FitIndentsToFrame == true && width > 0D) {
            FitParagraphIndentsToFrame(width, ref leftIndent, ref rightIndent, ref firstLineIndent);
        }

        double textWidth = width - leftIndent - rightIndent;
        if (textWidth <= 0 || double.IsNaN(textWidth) || double.IsInfinity(textWidth)) {
            throw new ArgumentException("Paragraph left and right indents must leave a positive text width.");
        }

        double firstLineWidth = textWidth - firstLineIndent;
        if (firstLineWidth <= 0 || double.IsNaN(firstLineWidth) || double.IsInfinity(firstLineWidth)) {
            throw new ArgumentException("Paragraph first line indent must leave a positive text width.");
        }

        return (x + leftIndent, textWidth, x + leftIndent + firstLineIndent, firstLineWidth);
    }

    private const double MinimumFittedParagraphTextWidth = 12D;

    /// <summary>Narrows positive indents so the text keeps a minimal width in a frame they would otherwise fill.</summary>
    private static void FitParagraphIndentsToFrame(double width, ref double leftIndent, ref double rightIndent, ref double firstLineIndent) {
        double minimum = Math.Min(width, MinimumFittedParagraphTextWidth);
        double excess = minimum - (width - leftIndent - rightIndent);
        double positive = Math.Max(0D, leftIndent) + Math.Max(0D, rightIndent);
        if (excess > 0D && positive > 0D) {
            double scale = Math.Max(0D, positive - excess) / positive;
            if (leftIndent > 0D) leftIndent *= scale;
            if (rightIndent > 0D) rightIndent *= scale;
        }

        double textWidth = width - leftIndent - rightIndent;
        double firstLineMinimum = Math.Min(textWidth, MinimumFittedParagraphTextWidth);
        if (firstLineIndent > 0D && textWidth - firstLineIndent < firstLineMinimum) {
            firstLineIndent = Math.Max(0D, textWidth - firstLineMinimum);
        }
    }

    private static bool TryApplyWidowControl(PdfParagraphStyle? style, int totalLineCount, int startLineIndex, ref int take, ref double heightSum, System.Collections.Generic.List<double> lineHeights, bool canMoveToNextPage) {
        if (style == null || take <= 0) {
            return false;
        }

        int minimumOrphanLines = ResolveMinimumOrphanLines(style);
        int minimumWidowLines = ResolveMinimumWidowLines(style);
        if (minimumOrphanLines <= 1 && minimumWidowLines <= 1) {
            return false;
        }

        int remainingLineCount = totalLineCount - startLineIndex;
        int afterTake = remainingLineCount - take;
        if (afterTake <= 0) {
            return false;
        }

        if (take < minimumOrphanLines && canMoveToNextPage) {
            return true;
        }

        if (afterTake < minimumWidowLines) {
            int linesToMove = minimumWidowLines - afterTake;
            if (take - linesToMove >= minimumOrphanLines) {
                for (int index = 0; index < linesToMove; index++) {
                    take--;
                    heightSum -= lineHeights[startLineIndex + take];
                }
            } else if (canMoveToNextPage) {
                return true;
            }
        }

        return false;
    }

    private static int ResolveMinimumOrphanLines(PdfParagraphStyle style) =>
        style.MinimumOrphanLines > 0 ? style.MinimumOrphanLines : style.WidowControl ? 2 : 0;

    private static int ResolveMinimumWidowLines(PdfParagraphStyle style) =>
        style.MinimumWidowLines > 0 ? style.MinimumWidowLines : style.WidowControl ? 2 : 0;

}
