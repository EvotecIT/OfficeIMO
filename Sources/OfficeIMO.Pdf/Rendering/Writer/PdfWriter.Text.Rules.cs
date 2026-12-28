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

    private static OfficeIMO.OfficeTextDecorationStyle RunStrikethroughStyle(OfficeIMO.OfficeTextDecorationStyle style) =>
        style == OfficeIMO.OfficeTextDecorationStyle.None ? OfficeIMO.OfficeTextDecorationStyle.Single : style;

    private static void AddSegmentTextRules(ref List<TextRule>? rules, RichSeg segment, PdfTextShowCommand? command, PdfCreateOptions options,
        double x, double width, double baseline, double fontSize, global::OfficeIMO.OfficeColor defaultColor) {
        if (!segment.Underline && !segment.Strike) return;
        global::OfficeIMO.OfficeColor color = segment.DecorationColor ?? segment.Color ?? defaultColor;
        if (segment.Underline) {
            (double offset, double thickness) = MeasureTextRule(segment.Font, segment.NamedFont, fontSize, underline: true, options, fontSize * -0.15D, 0.5D);
            if (segment.UnderlineStyle == OfficeIMO.OfficeTextDecorationStyle.Words) {
                // A gap without text has no words to rule.
                if (command != null) {
                    List<TextRule> words = rules ??= new List<TextRule>();
                    VisitRichWordDecorationAdvances(segment, command, options, (start, end) =>
                        words.Add(new TextRule(x + start, x + end, baseline + offset, thickness, color, OfficeIMO.OfficeTextDecorationStyle.Single)));
                }
            } else {
                AddTextRule(ref rules, new TextRule(x, x + width, baseline + offset, thickness, color, segment.UnderlineStyle));
            }
        }
        if (segment.Strike) {
            (double offset, double thickness) = MeasureTextRule(segment.Font, segment.NamedFont, fontSize, underline: false, options, fontSize * 0.32D, 0.5D);
            AddTextRule(ref rules, new TextRule(x, x + width, baseline + offset, thickness, color, segment.StrikethroughStyle));
        }
    }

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
        if (underline != OfficeIMO.OfficeTextDecorationStyle.None) {
            (double offset, double thickness) = MeasureTextRule(font, namedFont, fontSize, underline: true, options, fontSize * -0.15D, 0.5D);
            AddTextRule(ref rules, new TextRule(x, x + width, lineY + rise + offset, thickness, color, underline));
        }
        if (strike != OfficeIMO.OfficeTextDecorationStyle.None) {
            (double offset, double thickness) = MeasureTextRule(font, namedFont, fontSize, underline: false, options, fontSize * 0.32D, 0.5D);
            AddTextRule(ref rules, new TextRule(x, x + width, lineY + rise + offset, thickness, color, strike));
        }
    }

    /// <summary>Adds a rule, extending an equal one that ends where it starts so a line has no seams at its spaces.</summary>
    private static void AddTextRule(ref List<TextRule>? rules, TextRule rule) {
        if (rule.X2 <= rule.X1 || rule.Style == OfficeIMO.OfficeTextDecorationStyle.None) return;
        rules ??= new List<TextRule>();
        // A run can carry an underline and a strike, so its continuation is within the last two.
        for (int index = rules.Count - 1; index >= 0 && index >= rules.Count - 2; index--) {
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
