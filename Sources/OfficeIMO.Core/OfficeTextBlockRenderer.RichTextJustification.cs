using System.Text;

namespace OfficeIMO.Drawing;

internal static partial class OfficeTextBlockRenderer {
    private static StringBuilder AppendSvgJustifiedRichTextLine(
        this StringBuilder builder,
        OfficeRichTextLine line,
        double x,
        double baseline,
        double textLength,
        double rotationDegrees,
        double rotationCenterX,
        double rotationCenterY) {
        foreach (var segment in line.Segments) {
            if (segment.PreparedShaping == null) continue;
            var tokens = line.RenderTokens ?? throw new InvalidOperationException("Prepared SVG text requires its measured line tokens.");
            double gap = ResolveRichTextJustificationGap(tokens, textLength), cursor = x;
            bool hasWord = false;
            for (int index = 0; index < tokens.Count; index++) {
                var item = tokens[index];
                builder.AppendSvgRichTextSegment(item.Segment, cursor, baseline,
                    rotationDegrees, rotationCenterX, rotationCenterY);
                cursor += item.Width;
                if (item.IsWhitespace && hasWord && HasWordAfter(tokens, index + 1)) cursor += gap;
                hasWord |= !item.IsWhitespace;
            }
            return builder;
        }
        OfficeRichTextSegment first = line.Segments[0];
        double backgroundCursor = x;
        for (int i = 0; i < line.Segments.Count; i++) {
            OfficeRichTextSegment segment = line.Segments[i];
            builder.AppendSvgRichTextSegmentBackground(segment, backgroundCursor, baseline, rotationDegrees, rotationCenterX, rotationCenterY);
            backgroundCursor += segment.Width;
        }

        builder.Append("<text")
            .AppendNumberAttribute("x", x)
            .AppendNumberAttribute("y", baseline)
            .AppendAttribute("font-family", string.IsNullOrWhiteSpace(first.FontFamily) ? "Arial, sans-serif" : first.FontFamily)
            .AppendNumberAttribute("font-size", first.FontSize)
            .AppendAttribute("text-anchor", "start")
            .AppendNumberAttribute("textLength", textLength)
            .AppendAttribute("lengthAdjust", "spacing");

        if (RequiresSvgWhitespacePreserve(line)) {
            builder.Append(" xml:space=\"preserve\"");
        }

        if (Math.Abs(rotationDegrees) > 0.000001D) {
            builder.AppendRotateTransformAttribute(rotationDegrees, rotationCenterX, rotationCenterY);
        }

        builder.Append('>');
        for (int i = 0; i < line.Segments.Count; i++) {
            OfficeRichTextSegment segment = line.Segments[i];
            double renderedFontSize = ResolveRichTextRenderedFontSize(segment);
            bool linked = AppendSvgRichTextLinkStart(builder, segment.LinkUri);
            builder.Append("<tspan")
                .AppendAttribute("font-family", string.IsNullOrWhiteSpace(segment.FontFamily) ? "Arial, sans-serif" : segment.FontFamily)
                .AppendNumberAttribute("font-size", renderedFontSize)
                .AppendPaintAttribute("fill", segment.Color);

            if (segment.Baseline == OfficeTextBaseline.Superscript) {
                builder.AppendNumberAttribute("baseline-shift", segment.FontSize * 0.30D);
            } else if (segment.Baseline == OfficeTextBaseline.Subscript) {
                builder.AppendNumberAttribute("baseline-shift", -segment.FontSize * 0.15D);
            }

            AppendSvgFontFeatures(builder, segment.KerningFeatures);

            if (segment.Bold) {
                builder.Append(" font-weight=\"700\"");
            }

            if (segment.Italic) {
                builder.Append(" font-style=\"italic\"");
            }

            bool splitDecorations = RequiresSeparateSvgDecorations(
                segment.UnderlineStyle,
                segment.StrikethroughStyle);
            AppendSvgTextDecorationAttribute(
                builder,
                splitDecorations ? OfficeTextDecorationStyle.None : segment.UnderlineStyle,
                segment.StrikethroughStyle,
                segment.DecorationColor);
            builder.Append('>');
            if (splitDecorations) {
                builder.Append("<tspan");
                AppendSvgTextDecorationAttribute(
                    builder,
                    segment.UnderlineStyle,
                    OfficeTextDecorationStyle.None,
                    segment.DecorationColor);
                builder.Append('>')
                    .Append(OfficeSvgFormatting.Escape(segment.Text))
                    .Append("</tspan>");
            } else {
                builder.Append(OfficeSvgFormatting.Escape(segment.Text));
            }
            builder.Append("</tspan>");
            if (linked) builder.Append("</a>");
        }

        builder.Append("</text>");
        return builder;
    }

    internal static bool ShouldJustifyRichTextLine(OfficeRichTextLine line, int lineIndex, int lineCount, double availableWidth, OfficeAlignment alignment) {
        // An explicit tab is a fixed advance, including a zero-width overlap. Do
        // not discard its paint or move its following field through justification.
        foreach (OfficeRichTextSegment segment in line.Segments) if (segment.Text.Length == 0) return false;
        return OfficeAlignmentResolver.Justifies(alignment) &&
            (lineIndex < lineCount - 1 || OfficeAlignmentResolver.JustifiesLastLine(alignment)) &&
            availableWidth > line.Width + 0.01D &&
            CountRichTextJustifiableWords(line) > 1;
    }

    private static int CountRichTextJustifiableWords(OfficeRichTextLine line) {
        int words = 0;
        bool insideWord = false;
        for (int segmentIndex = 0; segmentIndex < line.Segments.Count; segmentIndex++) {
            string text = line.Segments[segmentIndex].Text;
            for (int i = 0; i < text.Length; i++) {
                if (char.IsWhiteSpace(text[i])) {
                    insideWord = false;
                } else if (!insideWord) {
                    words++;
                    insideWord = true;
                }
            }
        }

        return words;
    }

    private static void DrawRasterJustifiedRichTextLine(
        OfficeRasterCanvas canvas,
        OfficeRichTextLine line,
        double left,
        double availableWidth,
        double baseline,
        double rotationDegrees,
        double rotationCenterX,
        double rotationCenterY,
        bool flipHorizontal,
        bool flipVertical) {
        List<RichTextRenderToken> tokens = CreateRichTextRenderTokens(line, canvas);
        int gapCount = CountJustifiableRichTextGaps(tokens);
        if (gapCount == 0) {
            return;
        }

        double extraGap = ResolveRichTextJustificationGap(tokens, availableWidth);
        bool hasWordBefore = false;
        double cursor = left;
        for (int i = 0; i < tokens.Count; i++) {
            RichTextRenderToken token = tokens[i];
            double renderedFontSize = ResolveRichTextRenderedFontSize(token.Segment);
            double renderedBaseline = ResolveRichTextRenderedBaseline(token.Segment, baseline);
            double segmentTop = renderedBaseline - (renderedFontSize * 0.84D);
            if (token.IsWhitespace) {
                double whitespaceWidth = token.Width;
                if (hasWordBefore && HasWordAfter(tokens, i + 1)) {
                    whitespaceWidth += extraGap;
                }

                DrawRasterRichTextSegmentTokenBackground(
                    canvas,
                    token.Segment,
                    cursor,
                    segmentTop,
                    whitespaceWidth,
                    rotationDegrees,
                    rotationCenterX,
                    rotationCenterY,
                    flipHorizontal,
                    flipVertical);
                cursor += token.Width;
                if (hasWordBefore && HasWordAfter(tokens, i + 1)) {
                    cursor += extraGap;
                }

                continue;
            }

            DrawRasterRichTextSegmentTokenBackground(
                canvas,
                token.Segment,
                cursor,
                segmentTop,
                token.Width,
                rotationDegrees,
                rotationCenterX,
                rotationCenterY,
                flipHorizontal,
                flipVertical);
            using var preparedScope = canvas.PushPreparedShaping(token.Segment.PreparedShaping);
            using var segmentScope = canvas.PushCapturedTextSegment(token.Segment);
            canvas.DrawTextLineWithFeatures(token.Segment.KerningFeatures,
                token.Text,
                cursor,
                segmentTop,
                renderedFontSize,
                token.Segment.Color,
                token.Segment.Bold,
                token.Segment.Italic,
                OfficeAlignment.Left,
                rotationDegrees,
                rotationCenterX,
                rotationCenterY,
                token.Segment.Underline,
                token.Segment.Strikethrough,
                token.Segment.FontFamily,
                flipHorizontal,
                flipVertical,
                token.Segment.UnderlineStyle,
                token.Segment.StrikethroughStyle,
                token.Segment.DecorationColor);
            cursor += token.Width;
            hasWordBefore = true;
        }
    }

    internal static List<RichTextRenderToken> CreateRichTextRenderTokens(OfficeRichTextLine line, OfficeRasterCanvas canvas) =>
        CreateRichTextRenderTokens(line, canvas.CreateDrawingTextMetrics().RichTextMeasurement);

    internal static List<RichTextRenderToken> CreateRichTextRenderTokens(OfficeRichTextLine line, Func<string?, double, string?, OfficeFontStyle, double> measure) =>
        CreateRichTextRenderTokens(line, new OfficeRichTextMeasurement(measure));

    internal static List<RichTextRenderToken> CreateRichTextRenderTokens(OfficeRichTextLine line, OfficeRichTextMeasurement measure) {
        if (line.RenderTokens != null) return line.RenderTokens;
        var tokens = new List<RichTextRenderToken>();
        for (int segmentIndex = 0; segmentIndex < line.Segments.Count; segmentIndex++) {
            OfficeRichTextSegment segment = line.Segments[segmentIndex];
            string text = segment.Text;
            int tokenStart = 0;
            bool? whitespace = null;
            for (int i = 0; i < text.Length; i++) {
                bool currentWhitespace = char.IsWhiteSpace(text[i]);
                if (whitespace.HasValue && whitespace.Value != currentWhitespace) {
                    AddRichTextRenderToken(tokens, segment, tokenStart, i - tokenStart, whitespace.Value, measure);
                    tokenStart = i;
                }

                whitespace = currentWhitespace;
            }

            if (whitespace.HasValue) {
                AddRichTextRenderToken(tokens, segment, tokenStart, text.Length - tokenStart, whitespace.Value, measure);
            }
        }

        return tokens;
    }

    private static void AddRichTextRenderToken(List<RichTextRenderToken> tokens, OfficeRichTextSegment segment,
        int start, int length, bool whitespace, OfficeRichTextMeasurement measure) {
        string text = segment.Text.Substring(start, length);
        if (text.Length == 0) {
            return;
        }

        OfficePreparedTextShaping? prepared = null;
        if (segment.PreparedShaping != null && !segment.PreparedShaping.TrySlice(start, length, out prepared))
            throw new InvalidOperationException("A prepared rich-text context cannot split at its qualified paint boundary.");
        double width = prepared?.Measure(ResolveRichTextRenderedFontSize(segment)) ?? measure.Measure(text, segment);
        var paint = prepared == null ? segment : segment.WithLayout(text, width, prepared);
        tokens.Add(new RichTextRenderToken(paint, text, width, whitespace));
    }

    internal static double ResolveRichTextJustificationGap(List<RichTextRenderToken> tokens, double width) {
        int count = CountJustifiableRichTextGaps(tokens);
        if (count == 0) return 0D;
        double advance = 0D;
        foreach (RichTextRenderToken token in tokens) advance += token.Width;
        // Painting splits at adjustable spaces. Their contextual kern pairs no
        // longer contribute, so allocate against these actual token advances.
        return (width - advance) / count;
    }

    internal static int CountJustifiableRichTextGaps(List<RichTextRenderToken> tokens) {
        int gaps = 0;
        bool hasWordBefore = false;
        for (int i = 0; i < tokens.Count; i++) {
            if (tokens[i].IsWhitespace) {
                if (hasWordBefore && HasWordAfter(tokens, i + 1)) {
                    gaps++;
                }
            } else {
                hasWordBefore = true;
            }
        }

        return gaps;
    }

    internal static bool HasWordAfter(List<RichTextRenderToken> tokens, int startIndex) {
        for (int i = startIndex; i < tokens.Count; i++) {
            if (!tokens[i].IsWhitespace) {
                return true;
            }
        }

        return false;
    }

    private static bool RequiresSvgWhitespacePreserve(OfficeRichTextLine line) {
        for (int i = 0; i < line.Segments.Count; i++) {
            if (RequiresSvgWhitespacePreserve(line.Segments[i].Text)) {
                return true;
            }
        }

        return false;
    }

    internal readonly struct RichTextRenderToken {
        internal RichTextRenderToken(OfficeRichTextSegment segment, string text, double width, bool isWhitespace) {
            Segment = segment;
            Text = text;
            Width = width;
            IsWhitespace = isWhitespace;
        }

        internal OfficeRichTextSegment Segment { get; }

        internal string Text { get; }

        internal double Width { get; }

        internal bool IsWhitespace { get; }
    }

    private static void DrawRasterRichTextSegmentTokenBackground(
        OfficeRasterCanvas canvas,
        OfficeRichTextSegment segment,
        double x,
        double top,
        double width,
        double rotationDegrees,
        double rotationCenterX,
        double rotationCenterY,
        bool flipHorizontal,
        bool flipVertical) {
        if (!segment.BackgroundColor.HasValue || segment.BackgroundColor.Value.A == 0 || width <= 0D || segment.FontSize <= 0D) {
            return;
        }

        OfficeRichTextSegment backgroundSegment = new OfficeRichTextSegment(
            segment.Text,
            width,
            segment.FontSize,
            segment.Color,
            segment.Bold,
            segment.Italic,
            segment.Underline,
            segment.FontFamily,
            segment.Strikethrough,
            segment.BackgroundColor,
            segment.UnderlineStyle,
            segment.StrikethroughStyle,
            segment.Baseline);
        DrawRasterRichTextSegmentBackground(canvas, backgroundSegment, x, top, rotationDegrees, rotationCenterX, rotationCenterY, flipHorizontal, flipVertical);
    }
}
