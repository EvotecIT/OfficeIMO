using OfficeIMO.Drawing;

namespace OfficeIMO.PowerPoint;

internal static partial class PowerPointSlideImageRenderer {
    // Measured in PowerPoint, in shares of the letter size. A stacked letter takes 7/6 of the height of its font, which is taller for
    // Latin fonts than for East Asian ones. Lines that start at the side keep the room below their baseline on the left.
    private const double StackedLatinLetter = 1.3033D;
    private const double StackedEastAsianLetter = 7D / 6D;
    private const double LatinDescent = 0.212D;
    private const double EastAsianDescent = 0.141D;
    private const double VerticalLineBelowBaseline = 0.255D;
    private const double MiddleAboveBaseline = 0.35D;
    private const double VerticalMarkShift = 0.55D;

    /// <summary>How text that goes from top to bottom sets its letters and lines.</summary>
    private readonly struct PowerPointVerticalText {
        internal PowerPointVerticalText(bool stacked, bool leftToRight) => (Stacked, LeftToRight) = (stacked, leftToRight);

        /// <summary>Every letter is upright, one below the other. Otherwise only East Asian letters are.</summary>
        internal bool Stacked { get; }

        /// <summary>The first line is the one on the left.</summary>
        internal bool LeftToRight { get; }
    }

    private static PowerPointVerticalText? ResolveVerticalText(PowerPointTextBox textBox) =>
        PowerPointEffectiveRunStyleResolver.ResolveBodyAttribute(textBox, "vert") switch {
            "eaVert" => new PowerPointVerticalText(stacked: false, leftToRight: false),
            "mongolianVert" => new PowerPointVerticalText(stacked: false, leftToRight: true),
            "wordArtVert" => new PowerPointVerticalText(stacked: true, leftToRight: true),
            "wordArtVertRtl" => new PowerPointVerticalText(stacked: true, leftToRight: false),
            _ => null
        };

    /// <summary>The width of a line of stacked letters as a multiple of a level line.</summary>
    private static double StackedLineShare(PowerPointTextBox textBox, IReadOnlyList<OfficeRichTextRun> runs) =>
        ResolveVerticalText(textBox) is { Stacked: true } && runs.Any(run => OfficeTextElements.Split(run.Text).Any(letter => !IsEastAsianLetter(letter)))
            ? StackedLatinLetter / PowerPointEffectiveParagraphStyle.SingleLineFactor : 1D;

    /// <summary>Measures text along its line, where upright letters take other room than in a level one.</summary>
    private static Func<string?, double, string?, OfficeFontStyle, double> MeasureAlongLine(PowerPointTextBox textBox,
        Func<string?, double, string?, OfficeFontStyle, double> measure) => ResolveVerticalText(textBox) is not { } vertical ? measure
        : (text, size, family, style) => {
            double width = 0D;
            foreach ((string part, bool upright) in SplitVerticalLetters(text ?? string.Empty, vertical.Stacked))
                width += upright ? UprightAdvance(part, size, vertical.Stacked) : measure(part, size, family, style);
            return width;
        };

    /// <summary>Text in the parts that are drawn on their own: each upright letter, and what lies on its side between them.</summary>
    private static IEnumerable<(string Text, bool Upright)> SplitVerticalLetters(string text, bool stacked) {
        int start = 0, position = 0;
        foreach (string letter in OfficeTextElements.Split(text)) {
            bool upright = stacked ? !LiesOnItsSide(letter) && "()[]{}".IndexOf(letter[0]) < 0
                : IsEastAsianLetter(letter) && !LiesOnItsSide(letter);
            if (upright) {
                if (position > start) yield return (text.Substring(start, position - start), false);
                yield return (letter, true);
                start = position + letter.Length;
            }
            position += letter.Length;
        }
        if (position > start) yield return (text.Substring(start, position - start), false);
    }

    private static bool IsEastAsianLetter(string letter) =>
        letter[0] == '\u3000' || !char.IsWhiteSpace(letter[0]) && OfficeTextElements.IsVerticalMixedOrientationUpright(letter);

    // The vertical forms of brackets, dashes and the long vowel mark look like their level forms on their side.
    private static bool LiesOnItsSide(string letter) => letter[0] is >= '\u3008' and <= '\u3011' or >= '\u3014' and <= '\u301F' or '\u30A0' or '\u30FC'
        or '\uFF08' or '\uFF09' or '\uFF0D' or >= '\uFF1A' and <= '\uFF1E' or '\uFF3B' or '\uFF3D' or '\uFF3F' or >= '\uFF5B' and <= '\uFF60' or '\uFFE3';

    // Commas and full stops move from the lower left to the upper right of their square.
    private static bool MovesToTheTop(string letter) => letter[0] is '\u3001' or '\u3002' or '\uFF0C' or '\uFF0E';

    private static double UprightAdvance(string letter, double size, bool stacked) =>
        size * (!stacked || MovesToTheTop(letter) ? 1D : IsEastAsianLetter(letter) ? StackedEastAsianLetter : StackedLatinLetter);

    /// <summary>
    /// Draws a paragraph of text from top to bottom. Its lines are laid out level, with <paramref name="left"/> and <paramref name="top"/>
    /// in the level text. The space before the paragraph stays on the right of its first line, also where lines go from left to right, and <paramref name="level"/> turns what lies on its side. Upright letters only follow the shape itself.
    /// </summary>
    private static void DrawVerticalParagraph(OfficeDrawing drawing, PowerPointVerticalText vertical, OfficeRichTextParagraph paragraph, double left, double top,
        double width, double middle, double spaceBefore, bool wrap, Func<string?, double, string?, OfficeFontStyle, double> measure,
        Func<string?, double, string?, OfficeFontStyle, double> measureLetters, OfficeImageFrameTransform? level, OfficeImageFrameTransform upright,
        double lineShare, CancellationToken cancellationToken) {
        OfficeRichTextBlockLayout layout = OfficeDrawingTextLayout.CreateParagraphs(new[] { paragraph }, width, double.MaxValue, measure, wrap: wrap,
            cancellationToken: cancellationToken);
        double centerX = drawing.Width / 2D, centerY = drawing.Height / 2D;
        foreach (OfficeRichTextLine line in layout.Lines) {
            double lineHeight = OfficeTextBlockRenderer.ResolveRichTextRenderLineHeight(line, layout.LineHeight);
            double bottom = (vertical.LeftToRight ? 2D * middle - top - lineHeight + spaceBefore : top) + lineHeight;
            top += lineHeight;
            spaceBefore = 0D;
            double largest = line.Segments.Where(segment => segment.Text.Length > 0).Select(segment => segment.FontSize).DefaultIfEmpty(0D).Max();
            // Letters of every size share the middle of the line.
            double center = bottom - largest * (vertical.Stacked ? PowerPointEffectiveParagraphStyle.SingleLineFactor * lineShare / 2D : VerticalLineBelowBaseline + MiddleAboveBaseline);
            double x = left + line.OffsetX;
            foreach (OfficeRichTextSegment segment in line.Segments) {
                cancellationToken.ThrowIfCancellationRequested();
                // Raised and lowered letters are smaller than the size of their text.
                double size = segment.FontSize, letterSize = OfficeTextBlockRenderer.ResolveRichTextRenderedFontSize(segment);
                double at = x, baseline = center + size * MiddleAboveBaseline;
                if (segment.TabLinePaint is { } underline) {
                    var rule = new OfficeDrawing(Math.Max(0.01D, underline.Right), Math.Max(0.01D, underline.Bottom));
                    rule.AddShape(underline.ToShape(), underline.Left, underline.Top);
                    drawing.AddDrawingForClippedRendering(rule, at, baseline, level);
                }
                foreach ((string part, bool isUpright) in SplitVerticalLetters(segment.Text, vertical.Stacked)) {
                    double letterWidth = measureLetters(part, letterSize, segment.FontFamily, segment.FontStyle);
                    double advance = isUpright ? UprightAdvance(part, letterSize, vertical.Stacked) : letterWidth;
                    if (!isUpright) {
                        AddLetters(CreateRun(segment, part, plain: false), letterWidth, at, baseline, level);
                    } else {
                        AddLines(segment, at, center, advance);
                        if (!string.IsNullOrWhiteSpace(part)) {
                            double shift = MovesToTheTop(part) ? letterSize * VerticalMarkShift : 0D;
                            double foot = at + advance - letterSize * (IsEastAsianLetter(part) ? EastAsianDescent : LatinDescent) - shift;
                            // The level text is turned clockwise around the middle of the shape.
                            AddLetters(CreateRun(segment, part, plain: true), letterWidth,
                                centerX - (center - centerY) - letterWidth / 2D + shift, centerY + foot - centerX, upright);
                        }
                    }
                    at += advance;
                }
                x += segment.Width;
            }
        }

        void AddLetters(OfficeRichTextRun run, double letterWidth, double x, double baseline, OfficeImageFrameTransform? transform) {
            const double ratio = 0.7D;
            double height = run.FontSizePoints * 1.5D, boxWidth = Math.Max(0.01D, letterWidth);
            OfficeRichTextParagraph letters = CreateRenderedParagraph(new[] { run }, null, OfficeAlignment.Left, OfficeLineSpacing.Exact(OfficeLength.Points(height)),
                OfficeTextParagraphIndent.Empty, null, ratio, null,
                // With tab stops, a space at the start of a part keeps its place.
                new OfficeTextTabStops(Array.Empty<OfficeTextTabStop>()).ForSlideText(rightToLeft: false), hangsPunctuation: false);
            var content = new OfficeDrawing(boxWidth, height);
            content.AddRichTextParagraphs(new[] { letters }, 0D, 0D, boxWidth, height, wrapText: false);
            drawing.AddDrawingForClippedRendering(content, x, baseline - height * ratio, transform);
        }

        // The highlight and the lines of upright letters follow the line, not the letter.
        void AddLines(OfficeRichTextSegment segment, double x, double center, double advance) {
            double size = segment.FontSize;
            OfficeColor color = segment.DecorationColor ?? segment.Color;
            if (segment.BackgroundColor is { } highlight) {
                OfficeShape box = OfficeShape.Rectangle(advance, size * PowerPointEffectiveParagraphStyle.SingleLineFactor);
                box.FillColor = highlight;
                box.StrokeColor = null;
                Add(box, center - size * PowerPointEffectiveParagraphStyle.SingleLineFactor / 2D);
            }
            if (segment.Underline) Add(OfficeTextDecorationGeometry.CreateHorizontalBand(advance, size * 0.07D, segment.UnderlineStyle, color),
                center + size * (vertical.Stacked ? 0.5D : MiddleAboveBaseline + 0.07D));
            if (segment.Strikethrough) Add(OfficeTextDecorationGeometry.CreateHorizontalBand(advance, size * 0.05D, segment.StrikethroughStyle, color), center);

            void Add(OfficeShape shape, double y) {
                var content = new OfficeDrawing(Math.Max(0.01D, shape.Width), Math.Max(0.01D, shape.Height));
                content.AddShape(shape, 0D, 0D);
                drawing.AddDrawingForClippedRendering(content, x, y, level);
            }
        }
    }

    private static OfficeRichTextRun CreateRun(OfficeRichTextSegment segment, string text, bool plain) => new(segment.FontSize, text, segment.Color,
        segment.Bold, segment.Italic, !plain && segment.Underline, segment.FontFamily, !plain && segment.Strikethrough, plain ? null : segment.BackgroundColor,
        plain ? OfficeTextDecorationStyle.None : segment.UnderlineStyle, plain ? OfficeTextDecorationStyle.None : segment.StrikethroughStyle, segment.Baseline, null) {
        AutomaticPairKerningThreshold = segment.AutomaticPairKerningThreshold, LanguageId = segment.LanguageId, LinkUri = segment.LinkUri,
        LinkDestinationName = segment.LinkDestinationName, DecorationColor = segment.DecorationColor
    };
}
