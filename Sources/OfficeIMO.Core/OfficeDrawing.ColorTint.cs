namespace OfficeIMO.Drawing;

public sealed partial class OfficeDrawing {
    /// <summary>
    /// Recolors paint-producing vector elements while preserving their original alpha.
    /// Used by uncolored pattern consumers after cloning a reusable tile scene.
    /// </summary>
    internal void ApplyColorTint(OfficeColor tint) => ApplyColorTint(new PaintTint(tint, fullOpacity: false));

    private void ApplyColorTint(PaintTint tint) {
        for (int i = 0; i < _elements.Count; i++) {
            OfficeDrawingElement current = _elements[i];
            OfficeDrawingElement? replacement = null;
            if (current is OfficeDrawingShape drawingShape) {
                OfficeShape shape = drawingShape.Shape;
                if (tint.Map != null) {
                    shape.MapColors(tint.Map);
                    continue;
                }
                if (shape.FillColor.HasValue && shape.FillColor.Value.A > 0) shape.FillColor = WithTint(shape.FillColor.Value, tint);
                if (shape.StrokeColor.HasValue && shape.StrokeColor.Value.A > 0) shape.StrokeColor = WithTint(shape.StrokeColor.Value, tint);
                if (tint.FullOpacity) {
                    // Shapes with no opacity still cover their area.
                    shape.FillOpacity = 1D;
                    shape.StrokeOpacity = 1D;
                }
            } else if (current is OfficeDrawingText text) {
                replacement = new OfficeDrawingText(
                    text.Text, text.X, text.Y, text.Width, text.Height, text.Font,
                    WithTint(text.Color ?? OfficeColor.Black, tint), text.Alignment, text.LineHeight,
                    text.VerticalAlignment, text.RotationDegrees, text.RotationCenterX, text.RotationCenterY,
                    text.WrapText, text.ShrinkToFit, text.StackedText, text.FlipHorizontal, text.FlipVertical,
                    text.Padding, text.ParagraphIndent, text.OverflowBehavior, text.TextAdvanceWidth,
                    text.UnderlineStyle, text.StrikethroughStyle, text.Baseline, text.BaselineLevel,
                    text.BaselineScale, text.BaselineOffset,
                    text.DecorationColor.HasValue ? WithTint(text.DecorationColor.Value, tint) : null,
                    text.FeatureSettings,
                    text.FontPalette,
                    text.TextDirection);
                text.CopyPaintTo((OfficeDrawingText)replacement);
                if (text.OutlineStrokeColor is { } textStroke) {
                    ((OfficeDrawingText)replacement).OutlineStrokeColor = WithTint(textStroke, tint);
                }
            } else if (current is OfficeDrawingRichText richText) {
                var runs = new List<OfficeRichTextRun>(richText.Runs.Count);
                for (int runIndex = 0; runIndex < richText.Runs.Count; runIndex++) {
                    OfficeRichTextRun run = richText.Runs[runIndex];
                    runs.Add(TintRichTextRun(run, tint));
                }
                var paragraphs = new List<OfficeRichTextParagraph>(richText.Paragraphs.Count);
                foreach (OfficeRichTextParagraph paragraph in richText.Paragraphs) {
                    var paragraphRuns = new List<OfficeRichTextRun>(paragraph.Runs.Count);
                    foreach (OfficeRichTextRun run in paragraph.Runs) paragraphRuns.Add(TintRichTextRun(run, tint));
                    OfficeRichTextParagraph tinted = (paragraph.Label == null
                        ? new OfficeRichTextParagraph(paragraphRuns, paragraph.Alignment, paragraph.LineSpacing, paragraph.Margins, paragraph.Indent)
                        : new OfficeRichTextParagraph(paragraphRuns, paragraph.Label.WithRun(TintRichTextRun(paragraph.Label.Run, tint)), paragraph.Alignment, paragraph.LineSpacing, paragraph.Margins, paragraph.Indent)).WithTabStops(TintTabStops(paragraph.TabStops, tint));
                    tinted.SuppressAutomaticHyphenation = paragraph.SuppressAutomaticHyphenation;
                    tinted.Hyphenation = paragraph.Hyphenation;
                    tinted.ContinuesInNextRegion = paragraph.ContinuesInNextRegion;
                    tinted.UsesPublisherFontMetrics = paragraph.UsesPublisherFontMetrics;
                    tinted.KeepsFractionalAdvances = paragraph.KeepsFractionalAdvances;
                    tinted.UsesPublisherKerningContext = paragraph.UsesPublisherKerningContext;
                    tinted.NativeFlowPlan = paragraph.NativeFlowPlan;
                    paragraphs.Add(tinted);
                }
                replacement = new OfficeDrawingRichText(
                    runs, richText.X, richText.Y, richText.Width, richText.Height, richText.Alignment,
                    richText.LineHeight, richText.VerticalAlignment, richText.RotationDegrees,
                    richText.RotationCenterX, richText.RotationCenterY, richText.WrapText, richText.ShrinkToFit,
                    richText.FlipHorizontal, richText.FlipVertical, richText.Padding, richText.ParagraphIndent, allowOverflow: true)
                    .WithParagraphs(paragraphs).WithTextAreaAlignment(richText.TextAreaAlignment);
                ((OfficeDrawingRichText)replacement).NormalizeHorizontalPaint = richText.NormalizeHorizontalPaint;
                ((OfficeDrawingRichText)replacement).NativePublisherFrame = richText.NativePublisherFrame;
            } else if (current is OfficeDrawingGroup group) {
                OfficeDrawing child = group.InnerDrawing.Clone();
                child.ApplyColorTint(tint);
                replacement = group.ActualText == null
                    ? new OfficeDrawingGroup(child, group.X, group.Y, group.ClipPath, group.ContentOffsetX, group.ContentOffsetY, group.FrameTransform)
                    : new OfficeDrawingGroup(child, group.X, group.Y, group.ClipPath, group.ContentOffsetX, group.ContentOffsetY, group.FrameTransform, group.ActualText, group.ActualTextAnchorX, group.ActualTextAnchorY);
            } else if (current is OfficeDrawingEffectGroup effectGroup) {
                OfficeDrawing child = effectGroup.InnerDrawing.Clone();
                child.ApplyColorTint(tint);
                replacement = new OfficeDrawingEffectGroup(child, effectGroup.Transform, tint.FullOpacity ? OfficeBlendMode.Normal : effectGroup.BlendMode,
                    tint.FullOpacity ? null : effectGroup.SoftMask, tint.Opacity(effectGroup.Opacity)) {
                    UnfilteredGeometryBounds = effectGroup.UnfilteredGeometryBounds,
                    IsSvgMarkerPaint = effectGroup.IsSvgMarkerPaint,
                    HasCompleteLocalPaintBounds = effectGroup.HasCompleteLocalPaintBounds
                };
            } else if (current is OfficeDrawingTilingPattern pattern) {
                OfficeDrawing tile = pattern.InnerTile.Clone();
                tile.ApplyColorTint(tint);
                replacement = new OfficeDrawingTilingPattern(
                    tile, pattern.Area, pattern.HorizontalStep, pattern.VerticalStep,
                    pattern.RepeatX, pattern.RepeatY, pattern.Transform,
                    pattern.OriginX, pattern.OriginY, pattern.MaxTileCount, tint.Opacity(pattern.Opacity)) { PaintsRowsUpward = pattern.PaintsRowsUpward };
            } else if (tint.ImageMap != null && current is (OfficeDrawingImage or OfficeDrawingImagePattern)) {
                replacement = MapImage(current, tint.ImageMap);
            } else if (tint.FullOpacity && current is OfficeDrawingImage { IsSoftMasked: true } masked) {
                replacement = masked.CreateFrameCoverage();
            } else if (tint.FullOpacity && current is OfficeDrawingImage { Opacity: < 1D } image) {
                replacement = image.WithOpacity(tint.Opacity(image.Opacity));
            } else if (tint.FullOpacity && current is OfficeDrawingImagePattern { Opacity: < 1D } imagePattern) {
                replacement = imagePattern.WithOpacity(tint.Opacity(imagePattern.Opacity));
            }

            if (replacement != null) ReplaceElement(i, current, replacement);
        }
    }

    private void ReplaceElement(int index, OfficeDrawingElement current, OfficeDrawingElement replacement) {
        bool behindContent = _behindContentElements.Remove(current);
        _elements[index] = replacement;
        if (behindContent) _behindContentElements.Add(replacement);
    }

    private static OfficeColor WithTint(OfficeColor source, PaintTint tint) => tint.Apply(source);

    private static OfficeTextTabStops? TintTabStops(OfficeTextTabStops? tabs, PaintTint tint) {
        if (tabs == null) return null;
        var stops = new List<OfficeTextTabStop>(tabs.Stops.Count);
        foreach (OfficeTextTabStop stop in tabs.Stops) {
            OfficeTextTabLineLeader? leader = stop.LineLeader;
            if (leader?.Color is { } color) leader = new OfficeTextTabLineLeader(leader.Style, leader.DoubleLine,
                leader.Width, leader.WidthFontFraction, WithTint(color, tint));
            stops.Add(stop.WithLineLeader(leader).WithLeaderStyle(stop.LeaderStyle?.Tint(tint.Color)));
        }
        return new OfficeTextTabStops(stops, tabs.DefaultInterval, tabs.Origin).WithParagraphAlignment(tabs.AlignWithParagraph);
    }

    private static OfficeRichTextRun TintRichTextRun(OfficeRichTextRun run, PaintTint tint) => new OfficeRichTextRun(
        run.Text, run.FontSize, WithTint(run.Color, tint), run.Bold, run.Italic, run.Underline,
        run.FontFamily, run.Strikethrough, run.BackgroundColor.HasValue ? WithTint(run.BackgroundColor.Value, tint) : null,
        run.UnderlineStyle, run.StrikethroughStyle, run.Baseline, run.ParagraphIndent) { AutomaticPairKerningThreshold = run.AutomaticPairKerningThreshold, LanguageId = run.LanguageId, LinkUri = run.LinkUri, LinkDestinationName = run.LinkDestinationName, DecorationColor = run.DecorationColor.HasValue ? WithTint(run.DecorationColor.Value, tint) : null };
}
