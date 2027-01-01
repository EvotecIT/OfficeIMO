using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    /// <summary>One underline or strikethrough: its extent, centre line, thickness, colour and style.</summary>
    private readonly record struct TextRule(double X1, double X2, double Y, double Thickness, global::OfficeIMO.OfficeColor Color, OfficeIMO.OfficeTextDecorationStyle Style);

    private const double RoundedHeightLeadingRoundUp = 0.37D;

    /// <summary>Moves a baseline onto the grid the document's text is painted on, measured from the top of the page.</summary>
    private static double SnapTextBaseline(double baseline, PdfCreateOptions options) {
        if (options.TextPlacement is not { } placement) return baseline;
        double pageHeight = options.PageHeight.ToPoints();
        return placement.GetY(placement.GetGridLine(pageHeight - baseline), pageHeight);
    }

    /// <summary>
    /// Places a line of text on the grid the way Word does: the line's top, the space above it, its height, the space below it and the font's descent
    /// are each rounded, and the baseline follows from them. The text's box never reaches below the rounded end of its line. The unrounded layout continues below, so rounding never adds up over a page.
    /// </summary>
    private static double SnapRichLineBaseline(double baseline, RichLine line, PdfCreateOptions options) {
        if (options.TextPlacement is not { } placement) return baseline;
        if (line.FontDescent is not { } descent) return SnapTextBaseline(baseline, options);
        double pageHeight = options.PageHeight.ToPoints();
        (_, double bottom) = GetTextBoxRows(pageHeight - baseline - line.BaselineOffset, line, descent, placement);
        return placement.GetY(bottom - placement.GetGridLine(descent), pageHeight);
    }

    /// <summary>The grid lines the box of a line's text starts and ends on, without the space multiple line spacing adds below it.</summary>
    private static (double Top, double Bottom) GetTextBoxRows(double top, RichLine line, double descent, PdfTextPlacement placement) {
        // Multiple spacing rounds the whole line first and its extra leading on its own, which can leave the text's own box one
        // step taller. Word for Mac takes that leading from the rounded height of the text and rounds it up from a point measured from its output.
        double height = line.BaselineOffset + descent;
        double leading = line.FontLeading ?? 0D, above = 0D, below = leading;
        double heightRows = placement.GetGridLine(height), belowRows;
        if (placement.WholeAdvances) {
            // A paragraph's spacing belongs to its first and last line: the leading and the space after it are rounded together.
            above = line.SpaceAbove;
            below += line.SpaceBelow;
            belowRows = placement.GetGridLine(below);
        } else {
            belowRows = height > 0D ? Math.Floor(heightRows * leading / height + RoundedHeightLeadingRoundUp) : 0D;
        }
        double aboveRows = placement.GetGridLine(above), topRow = placement.GetGridLine(top - above) + aboveRows;
        double bottomRow = topRow + Math.Max(heightRows, placement.GetGridLine(above + height + below) - aboveRows - belowRows);
        if (line.FontLeading.HasValue) bottomRow = Math.Min(bottomRow, placement.GetGridLine(top + height + below));
        return (topRow, bottomRow);
    }

    /// <summary>Records the space a paragraph's first and last line actually got above and below them, for the rounding of their baselines.</summary>
    private static void SetParagraphSpacing(List<List<RichSeg>> lines, double before, double after) {
        foreach (List<RichSeg> segments in lines) {
            if (segments is not RichLine line) continue;
            line.SpaceAbove = line.IsFirstParagraphLine ? line.BarSpacingBefore + before : 0D;
            line.SpaceBelow = line.IsLastParagraphLine ? line.BarSpacingAfter + after : 0D;
        }
    }

    /// <summary>
    /// How far a line starts from the left edge of its frame. Word for Windows takes the edges of the frame from the grid, rounds the room beside
    /// centred or right-aligned text to whole steps and half of an odd one down. Word for Mac moves the left edge to the grid and rounds nothing else.
    /// A line of pictures alone is not rounded.
    /// </summary>
    private static double AlignRichLine(double columnLeft, double left, double available, double width, OfficeAlignment alignment, RichLineJustification justification, PdfCreateOptions options) {
        bool center = alignment == OfficeAlignment.Center || justification.AlignCenter;
        bool right = !center && (alignment == OfficeAlignment.Right || justification.AlignRight);
        double room = Math.Max(0D, available - width), start = center ? room / 2D : right ? room : 0D;
        if (options.TextPlacement is not { } placement || !justification.Segments.Exists(segment => segment.Text.Length > 0)) return start;
        if (!placement.WholeAdvances) return start + placement.GetEdgeColumn(left) * placement.Unit - left;
        if (!center && !right) return 0D;
        double leftColumn = placement.GetColumn(left, columnLeft), frame = (placement.GetColumn(left + available, columnLeft) - leftColumn) * placement.Unit;
        double columns = Math.Max(0D, placement.GetGridLine(frame - width * placement.AdvanceScale));
        return (leftColumn + (center ? Math.Floor(columns / 2D) : columns)) * placement.Unit - left;
    }

    /// <summary>The bar through the middle of a crossed-out picture, in points, whatever the size of its run.</summary>
    private const double CrossedOutPictureBar = 1.5D;

    /// <summary>
    /// Measures a rule from the baseline to its centre. Text painted on a device grid takes the position and thickness the
    /// font asks for, where the position is the rule's upper edge; other text uses fixed proportions of the font size.
    /// </summary>
    private static (double Offset, double Thickness) MeasureTextRule(PdfStandardFont font, PdfNamedFontFace? namedFont,
        double fontSize, bool underline, PdfCreateOptions options, double fallbackOffset, double fallbackThickness) {
        if (options.TextPlacement is { } placement && fontSize > 0D) {
            OfficeOpenTypeDecorationMetrics? metrics = ResolveFontDecorationMetrics(font, namedFont, options);
            if ((underline ? metrics?.Underline : metrics?.Strikethrough) is { } metric) {
                metric.GetDeviceMetrics(fontSize, placement.Unit, out double top, out double thickness);
                return (top - thickness / 2D, thickness);
            }
        }
        return (fallbackOffset, fallbackThickness);
    }

    /// <summary>
    /// Measures the two lines of a double rule from the baseline to their centres, on the device grid the text is painted on.
    /// A double strike keeps the single strike's place free and has a line of the same thickness on each side of it. The lines of
    /// a double underline are half as thick as a single one and at least a point apart: the first starts halfway to the single
    /// underline, and the second ends no higher than that underline and, for small text, no lower than the font's descent.
    /// </summary>
    private static bool TryMeasureDoubleTextRule(PdfStandardFont font, PdfNamedFontFace? namedFont, double fontSize, bool underline,
        PdfCreateOptions options, double offset, double thickness, out double upper, out double lower, out double lineThickness) {
        upper = lower = offset;
        lineThickness = thickness;
        if (options.TextPlacement is not { } placement || fontSize <= 0D) return false;
        if (!underline) {
            upper = offset + thickness;
            lower = offset - thickness;
            return true;
        }
        (upper, lower, lineThickness) = MeasureDoubleUnderline(offset, thickness, placement.Unit, MeasureDeviceLine(font, namedFont, fontSize, options, placement.Unit).Descent);
        return true;
    }

    private static (double Upper, double Lower, double Thickness) MeasureDoubleUnderline(double offset, double thickness, double unit, double descent) {
        double bottom = Math.Round((thickness / 2D - offset) / unit);
        double line = Math.Ceiling(Math.Round(thickness / unit) / 2D), gap = Math.Round(1D / unit);
        double first = Math.Ceiling((bottom - Math.Round(thickness / unit)) / 2D);
        double second = Math.Max(bottom, first + 2D * line + gap) - line;
        if (first > 0D && second + line > Math.Max(bottom, descent)) {
            first = Math.Max(0D, descent - 2D * line - gap);
            second = Math.Max(bottom, Math.Max(descent, first + 2D * line + 1D)) - line;
        }
        return (-(first + line / 2D) * unit, -(second + line / 2D) * unit, line * unit);
    }

    /// <summary>Adds the rule of a stretch of text where its font places it.</summary>
    private static void AddMeasuredTextRule(ref List<TextRule>? rules, double x1, double x2, double baseline, PdfStandardFont font, PdfNamedFontFace? namedFont,
        double fontSize, bool underline, PdfCreateOptions options, global::OfficeIMO.OfficeColor color, OfficeIMO.OfficeTextDecorationStyle style) {
        (double offset, double thickness) = MeasureTextRule(font, namedFont, fontSize, underline, options, fontSize * (underline ? -0.15D : 0.32D), 0.5D);
        AddTextRule(ref rules, x1, x2, baseline, offset, thickness, font, namedFont, fontSize, underline, options, color, style);
    }

    private static void AddTextRule(ref List<TextRule>? rules, double x1, double x2, double baseline, double offset, double thickness, PdfStandardFont font,
        PdfNamedFontFace? namedFont, double fontSize, bool underline, PdfCreateOptions options, global::OfficeIMO.OfficeColor color, OfficeIMO.OfficeTextDecorationStyle style) {
        if (style == OfficeIMO.OfficeTextDecorationStyle.Double && TryMeasureDoubleTextRule(font, namedFont, fontSize, underline, options, offset, thickness,
                out double upper, out double lower, out double line)) {
            AddTextRule(ref rules, new TextRule(x1, x2, baseline + upper, line, color, OfficeIMO.OfficeTextDecorationStyle.Single));
            AddTextRule(ref rules, new TextRule(x1, x2, baseline + lower, line, color, OfficeIMO.OfficeTextDecorationStyle.Single));
            return;
        }
        AddTextRule(ref rules, new TextRule(x1, x2, baseline + offset, thickness, color, style));
    }

    private static OfficeIMO.OfficeTextDecorationStyle RunStrikethroughStyle(OfficeIMO.OfficeTextDecorationStyle style) =>
        style == OfficeIMO.OfficeTextDecorationStyle.None ? OfficeIMO.OfficeTextDecorationStyle.Single : style;

    private static void AddSegmentTextRules(ref List<TextRule>? rules, RichSeg segment, PdfTextShowCommand? command, PdfCreateOptions options,
        double x, double width, double baseline, double fontSize, global::OfficeIMO.OfficeColor defaultColor) {
        if (!segment.Underline && !segment.Strike) return;
        global::OfficeIMO.OfficeColor color = segment.DecorationColor ?? segment.Color ?? defaultColor;
        if (segment.Underline) {
            if (segment.UnderlineStyle == OfficeIMO.OfficeTextDecorationStyle.Words) {
                // A gap without text has no words to rule.
                if (command != null) {
                    (double offset, double thickness) = MeasureTextRule(segment.Font, segment.NamedFont, fontSize, underline: true, options, fontSize * -0.15D, 0.5D);
                    AddWordTextRules(rules ??= new List<TextRule>(), segment, command, options, x, baseline + offset, thickness, color);
                }
            } else {
                AddMeasuredTextRule(ref rules, x, x + width, baseline, segment.Font, segment.NamedFont, fontSize, underline: true, options, color, segment.UnderlineStyle);
            }
        }
        if (segment.Strike)
            AddMeasuredTextRule(ref rules, x, x + width, baseline, segment.Font, segment.NamedFont, fontSize, underline: false, options, color, segment.StrikethroughStyle);
    }

    // Kept apart so text without word rules does not allocate the closure.
    private static void AddWordTextRules(List<TextRule> rules, RichSeg segment, PdfTextShowCommand command, PdfCreateOptions options,
        double x, double ruleY, double thickness, global::OfficeIMO.OfficeColor color) =>
        VisitRichWordDecorationAdvances(segment, command, options, (start, end) =>
            rules.Add(new TextRule(x + start, x + end, ruleY, thickness, color, OfficeIMO.OfficeTextDecorationStyle.Single)));

    /// <summary>Continues the rules of the run a space or tab belongs to across its width.</summary>
    private static void AddLeadingTextRules(ref List<TextRule>? rules, RichSeg segment, PdfCreateOptions options, double x, double width,
        double lineY, global::OfficeIMO.OfficeColor defaultColor, PdfStandardFont baseFont) {
        if (segment.LeadingTabLeader != PdfTabLeaderStyle.None) return;
        OfficeIMO.OfficeTextDecorationStyle underline = segment.LeadingUnderlineStyle, strike = segment.LeadingStrikethroughStyle;
        global::OfficeIMO.OfficeColor color = segment.LeadingDecorationColor ?? defaultColor;
        double fontSize = segment.LeadingDecorationFontSize, rise = segment.LeadingDecorationTextRise;
        PdfStandardFont font = segment.Font;
        PdfNamedFontFace? namedFont = segment.NamedFont;
        if (segment.LeadingIsTab) {
            // Word processors rule tabs like the text around them.
            if (options.TextPlacement == null) return;
            if (segment.SourceTabRun is { } tab) {
                underline = tab.Underline ? tab.UnderlineStyle : OfficeIMO.OfficeTextDecorationStyle.None;
                strike = tab.Strikethrough ? RunStrikethroughStyle(tab.StrikethroughStyle) : OfficeIMO.OfficeTextDecorationStyle.None;
                color = tab.DecorationColor ?? tab.Color ?? defaultColor;
            } else if (segment.Text.Length == 0 && segment.InlineElement == null) {
                underline = segment.Underline ? segment.UnderlineStyle : OfficeIMO.OfficeTextDecorationStyle.None;
                strike = segment.Strike ? segment.StrikethroughStyle : OfficeIMO.OfficeTextDecorationStyle.None;
                color = segment.DecorationColor ?? segment.Color ?? defaultColor;
            }
            if (underline == OfficeIMO.OfficeTextDecorationStyle.Words) underline = OfficeIMO.OfficeTextDecorationStyle.None;
            // The text after the tab can be set differently from the run that holds the tab.
            if (segment.SourceTabRun is { } source && fontSize > 0D) {
                font = ResolveFontForRun(source, baseFont);
                namedFont = options.TryResolveNamedFontFace(source.FontFamily, source.Bold, source.Italic, out PdfNamedFontFace face) ? face : null;
            } else {
                fontSize = EffectiveRichFontSize(segment.FontSize, segment.Baseline);
                rise = TextRiseForBaseline(segment.FontSize, segment.Baseline) + segment.LineAlignmentRise;
            }
        } else if (!segment.LeadingSpaceIsExpandable) {
            return;
        }
        AddMeasuredTextRule(ref rules, x, x + width, lineY + rise, font, namedFont, fontSize, underline: true, options, color, underline);
        AddMeasuredTextRule(ref rules, x, x + width, lineY + rise, font, namedFont, fontSize, underline: false, options, color, strike);
    }

    /// <summary>Adds a rule, extending an equal one that ends where it starts so a line has no seams at its spaces.</summary>
    /// <summary>The strike of a run over a picture in it, where text has it or through the picture's middle.</summary>
    private static void AddPictureStrike(ref List<TextRule>? rules, RichSeg segment, double x, double baseline, double fontSize,
        PdfCreateOptions options, global::OfficeIMO.OfficeColor color) {
        var picture = (PdfInlineImage)segment.InlineElement!;
        if ((picture.StrikePlacement & (PdfInlineImageStrike.Text | PdfInlineImageStrike.Middle)) == 0) return;
        (double offset, double thickness) = MeasureTextRule(segment.Font, segment.NamedFont, fontSize, underline: false, options, fontSize * 0.32D, 0.5D);
        AddTextRule(ref rules, x, x + picture.Width.ToPoints(), baseline,
            (picture.StrikePlacement & PdfInlineImageStrike.Middle) != 0 ? GetPictureMiddle(picture) : offset, thickness,
            segment.Font, segment.NamedFont, fontSize, underline: false, options, color, segment.StrikethroughStyle);
    }

    private static double GetPictureMiddle(PdfInlineImage picture) => picture.BaselineOffset.ToPoints() + picture.Height.ToPoints() / 2D;

    private static void AddTextRule(ref List<TextRule>? rules, TextRule rule) {
        if (rule.X2 <= rule.X1 || rule.Style == OfficeIMO.OfficeTextDecorationStyle.None) return;
        rules ??= new List<TextRule>();
        // A run can carry a double underline and a double strike, so its continuation is within the last four.
        for (int index = rules.Count - 1; index >= 0 && index >= rules.Count - 4; index--) {
            TextRule last = rules[index];
            if (Math.Abs(last.X2 - rule.X1) < 0.01D && Math.Abs(last.Y - rule.Y) < 0.001D && Math.Abs(last.Thickness - rule.Thickness) < 0.001D &&
                last.Style == rule.Style && last.Color == rule.Color) {
                rules[index] = last with { X2 = rule.X2 };
                return;
            }
        }
        rules.Add(rule);
    }

    private static void AppendTextRules(StringBuilder sb, List<TextRule> rules, bool artifact, PdfCreateOptions options) {
        PaintGrid? grid = PaintGrid.For(options);
        foreach (TextRule rule in rules) {
            AppendArtifactBegin(sb, artifact);
            (double center, double thickness) = grid?.SnapRule(rule.Y, rule.Thickness) ?? (rule.Y, rule.Thickness);
            AppendPageTextDecorationLine(sb, grid?.SnapX(rule.X1) ?? rule.X1, grid?.SnapX(rule.X2) ?? rule.X2, center, thickness, rule.Color, rule.Style);
            AppendArtifactEnd(sb, artifact);
        }
    }
}
