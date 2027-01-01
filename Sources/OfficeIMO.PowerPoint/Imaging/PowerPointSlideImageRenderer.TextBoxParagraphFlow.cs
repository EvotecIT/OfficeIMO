using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    internal static partial class PowerPointSlideImageRenderer {
        // Measured in PowerPoint: the part of the letter size that a line of single spacing leaves below its baseline, the room letters
        // take there, and how far down the baseline is in lines of exact or wide spacing.
        private const double SpaceBelowBaseline = 0.26D;
        private const double LettersBelowBaseline = 0.225D;
        private const double BaselineInWideLine = 0.75D;

        /// <summary>
        /// Where the baseline is in the height of a line, or null for the usual place. Lines closer than single ones lose the space
        /// above their letters, and the letters keep theirs below.
        /// </summary>
        private static double? ResolveBaselineRatio(double lineFactor, bool exact) {
            const double single = PowerPointEffectiveParagraphStyle.SingleLineFactor;
            if (exact) return BaselineInWideLine;
            if (Math.Abs(lineFactor - single) < 0.0001D) return null;
            return lineFactor < single ? Math.Max(0D, 1D - SpaceBelowBaseline / lineFactor)
                : Math.Max(BaselineInWideLine, (single - SpaceBelowBaseline) / lineFactor);
        }

        private static List<PowerPointParagraphDrawing> CreateTextBoxParagraphDrawings(
            PowerPointTextBox textBox,
            IReadOnlyList<PowerPointParagraph> paragraphs,
            PowerPointParagraphNumberingState numberingState,
            double textWidth,
            PowerPointShapeBoundsMapping mapping,
            OfficeXmlNode colorScheme, Func<string?, double, string?, OfficeFontStyle, double> measure, string? defaultFontFamily,
            double fontScale = 1D, double lineSpaceReduction = 0D, bool wrap = true,
            CancellationToken cancellationToken = default, IReadOnlyList<PowerPointEffectiveParagraphStyle>? styles = null) {
            var results = new List<PowerPointParagraphDrawing>(paragraphs.Count);
            bool keepOuterSpacing = PowerPointEffectiveRunStyleResolver.ResolveBodyAttribute(textBox, "spcFirstLastPara") is "1" or "true";
            styles ??= ResolveParagraphStyles(textBox, paragraphs);
            measure = MeasureAlongLine(textBox, measure);
            for (int i = 0; i < paragraphs.Count; i++) {
                cancellationToken.ThrowIfCancellationRequested();
                PowerPointParagraph paragraph = paragraphs[i];
                PowerPointEffectiveParagraphStyle style = styles[i];
                // PowerPoint shows no marker, and advances no counter, for a paragraph without text.
                string? marker = paragraph.ShownInlineNodes.All(node => node.Text.Length == 0) ? null : numberingState.CreateMarker(style);
                OfficeTextParagraphIndent indent = CreateParagraphIndent(style, mapping);
                double rightMargin = wrap && !style.RightToLeft ? Math.Min(Math.Max(0D, mapping.MapHorizontalLength(style.RightMarginPoints)), Math.Max(0D, textWidth - 1D)) : 0D;
                double lineWidth = textWidth - rightMargin;
                OfficeAlignment alignment = MapTextAlignment(style.Alignment);
                OfficeRichTextRun? markerRun = marker == null ? null
                    : CreateMarkerRun(marker, textBox, paragraph, style, colorScheme, mapping, defaultFontFamily);
                List<OfficeRichTextRun> richRuns = CreateParagraphRichTextRuns(textBox, paragraph, colorScheme, mapping, defaultFontFamily, cancellationToken);
                if (fontScale != 1D) {
                    richRuns = ScaleTextBoxRuns(richRuns, fontScale, cancellationToken);
                    if (markerRun != null) markerRun = ScaleTextBoxRuns(new[] { markerRun }, fontScale, cancellationToken)[0];
                }
                // A paragraph past the shared layout limits cannot be built as one; the general layout clips and reports it.
                bool withinLimits = richRuns.Count < OfficeTextLayoutEngine.MaximumLayoutTextRuns &&
                    richRuns.Sum(run => (long)run.Text.Length) + (markerRun?.Text.Length ?? 0) <= OfficeTextLayoutEngine.MaximumLayoutTextCharacters;
                OfficeTextParagraphLabel? label = withinLimits ? CreateHangingLabel(markerRun, indent, alignment) : null;
                if (markerRun != null && label == null) richRuns.Insert(0, markerRun);
                double maxFontSize = richRuns.Count == 0
                    ? ScaledFontSize(ResolveParagraphFont(textBox, paragraph, mapping, defaultFontFamily).Size, fontScale)
                    : richRuns.Max(run => run.FontSize.ToPoints());
                // Spacing around the first and last paragraph is dropped unless the text body asks to keep it.
                double spaceBefore = i == 0 && !keepOuterSpacing ? 0D : style.SpacingBeforePoints(maxFontSize, mapping.MapVerticalLength);
                double spaceAfter = i == paragraphs.Count - 1 && !keepOuterSpacing ? 0D : style.SpacingAfterPoints(maxFontSize, mapping.MapVerticalLength);
                double lineHeight = style.ExactLineSpacingPoints is double exactPoints
                    ? Math.Max(1D, mapping.MapVerticalLength(exactPoints))
                    : Math.Max(1D, maxFontSize * StackedLineShare(textBox, richRuns) * Math.Max(0.01D, style.LineHeightFactor
                        - lineSpaceReduction * PowerPointEffectiveParagraphStyle.SingleLineFactor));
                double height, paintedHeight, measuredWidth;
                bool clipped;
                if (withinLimits) {
                    // Absolute leading and lines of one size share one exact advance; other lines follow their largest text.
                    OfficeLineSpacing lineSpacing = style.ExactLineSpacingPoints.HasValue || richRuns.All(run => run.FontSize.ToPoints() == maxFontSize)
                        ? OfficeLineSpacing.Exact(OfficeLength.Points(lineHeight)) : OfficeLineSpacing.Multiple(lineHeight / maxFontSize);
                    if (richRuns.Count == 0) {
                        OfficeFontInfo font = ResolveParagraphFont(textBox, paragraph, mapping, defaultFontFamily);
                        richRuns.Add(new OfficeRichTextRun(string.Empty, OfficeLength.Points(ScaledFontSize(font.Size, fontScale)),
                            ResolveParagraphTextColor(textBox, paragraph, colorScheme), fontFamily: font.FamilyName));
                    }
                    // Absolute leading must stay independent of run sizes, including
                    // the inherited style of explicit breaks. The paragraph owner also
                    // preserves continuation indentation on hard breaks.
                    OfficeRichTextHyphenation? softHyphens = TakeSoftHyphens(richRuns);
                    double lineFactor = lineHeight / maxFontSize;
                    bool wideLines = style.ExactLineSpacingPoints.HasValue || lineFactor > PowerPointEffectiveParagraphStyle.SingleLineFactor + 0.0001D;
                    double? baselineRatio = ResolveBaselineRatio(lineFactor, style.ExactLineSpacingPoints.HasValue);
                    Func<string, CancellationToken, IReadOnlyList<int>> wordBreaks = ResolveWordBreaks(textBox, paragraph);
                    OfficeTextTabStops? tabStops = richRuns.Any(run => run.Text.IndexOf('\t') >= 0) ? CreateTabStops(style, mapping) : null;
                    bool hangs = HangsPunctuation(textBox, paragraph);
                    var natural = OfficeDrawingTextLayout.CreateParagraphs(
                        new[] { CreateRenderedParagraph(richRuns, label, OfficeAlignment.Left, lineSpacing, indent, softHyphens, baselineRatio, wordBreaks, tabStops, hangs) },
                        wrap ? lineWidth : double.MaxValue, double.MaxValue, measure, wrap: wrap, cancellationToken: cancellationToken);
                    results.Add(PowerPointParagraphDrawing.FromRichText(richRuns, alignment, indent,
                        lineHeight, Math.Max(lineHeight, natural.Height),
                        // The letters of close lines reach above the first one, as in PowerPoint, and that takes no room in the frame.
                        baselineRatio is null || wideLines ? OfficeDrawingTextLayout.PaintedHeight(natural) : OfficeDrawingTextLayout.PaintedBounds(natural, null).Bottom,
                        spaceBefore, spaceAfter, natural.Width, natural.Clipped, lineSpacing, label, natural.Lines, softHyphens: softHyphens, baselineRatio: baselineRatio, wordBreaks: wordBreaks, tabStops: tabStops, hangsPunctuation: hangs, rightMargin: rightMargin,
                        unusedBelow: wideLines && ResolveVerticalText(textBox) is null && baselineRatio is { } ratio ? Math.Max(0D, lineHeight * (1D - ratio) - maxFontSize * LettersBelowBaseline) : 0D));

                    continue;
                }
                if (ShouldRenderParagraphRichText(richRuns, marker)) {
                    height = EstimateParagraphRichTextHeight(richRuns, maxFontSize, lineHeight, lineWidth, indent, out paintedHeight, out measuredWidth, out clipped, measure, cancellationToken);
                    results.Add(PowerPointParagraphDrawing.FromRichText(richRuns, alignment, indent, lineHeight, height, paintedHeight, spaceBefore, spaceAfter, measuredWidth, clipped, rightMargin: rightMargin));
                } else {
                    string text = richRuns.Count == 1 ? richRuns[0].Text : CreateParagraphPlainText(paragraph, marker);
                    OfficeFontInfo font = richRuns.Count == 1 ? new OfficeFontInfo(richRuns[0].FontFamily, richRuns[0].FontSize.ToPoints(), richRuns[0].FontStyle) : ResolveParagraphFont(textBox, paragraph, mapping, defaultFontFamily);
                    if (richRuns.Count != 1 && fontScale != 1D) font = new OfficeFontInfo(font.FamilyName, ScaledFontSize(font.Size, fontScale), font.Style);
                    height = EstimateParagraphTextHeight(text, font, lineHeight, lineWidth, indent, out paintedHeight, out measuredWidth, out clipped, measure, cancellationToken);
                    OfficeColor color = richRuns.Count == 1 ? richRuns[0].Color : ResolveParagraphTextColor(textBox, paragraph, colorScheme);
                    results.Add(PowerPointParagraphDrawing.FromText(text, font, color, alignment, indent, lineHeight, height, paintedHeight, spaceBefore, spaceAfter, measuredWidth, clipped, rightMargin));
                }
            }

            return results;
        }

        internal static PowerPointEffectiveParagraphStyle[] ResolveParagraphStyles(PowerPointTextBox textBox, IReadOnlyList<PowerPointParagraph> paragraphs) =>
            paragraphs.Select(paragraph => PowerPointEffectiveRunStyleResolver.ResolveParagraphFormatting(paragraph, textBox)).ToArray();

        private static OfficeRichTextRun CreateMarkerRun(string marker, PowerPointTextBox textBox, PowerPointParagraph paragraph,
            PowerPointEffectiveParagraphStyle style, OfficeXmlNode colorScheme, PowerPointShapeBoundsMapping mapping, string? defaultFontFamily) {
            PowerPointTextRun? firstRun = paragraph.ShownInlineNodes.FirstOrDefault(node => node.Run != null)?.Run;
            OfficeRichTextRun run = CreateRichTextRun(marker, firstRun, textBox, paragraph, colorScheme, mapping, markerRun: true, defaultFontFamily: defaultFontFamily);
            PowerPointEffectiveRunStyle text = firstRun == null ? ResolveParagraphStyle(paragraph, textBox)
                : PowerPointEffectiveRunStyleResolver.Resolve(firstRun, paragraph, PowerPointEffectiveRunStyleResolver.TextBoxListStyle(textBox),
                    PowerPointEffectiveRunStyleResolver.TextBoxMasterStyle(textBox));
            double size = text.FontSizePoints ?? PowerPointTextDefaults.DefaultFontSizePoints;
            string? family = ResolveThemeFontReference(style.BulletFontFamily, firstRun, paragraph, textBox) ?? text.FontName ?? run.FontFamily;
            return new OfficeRichTextRun(run.Text, OfficeLength.Points(mapping.MapFontSize(style.BulletFontSize(size))), run.Color,
                run.Bold, run.Italic, run.Underline, family, run.Strikethrough, run.BackgroundColor, run.UnderlineStyle,
                run.StrikethroughStyle, run.Baseline);
        }

        // A hanging first line puts the marker at the first-line position and the text at the left margin.
        private static OfficeTextParagraphLabel? CreateHangingLabel(OfficeRichTextRun? marker, OfficeTextParagraphIndent indent, OfficeAlignment alignment) {
            if (marker == null || alignment is not (OfficeAlignment.Left or OfficeAlignment.Justify)
                // Less than a point holds no marker. Converters round a paragraph without a hang to such a value.
                || indent.ContinuationLineOffset - indent.FirstLineOffset < 1D) return null;
            string text = marker.Text.TrimEnd();
            return text.Length == 0 ? null : OfficeTextParagraphLabel.AtPosition(new OfficeRichTextRun(text, marker.FontSize, marker.Color,
                    marker.Bold, marker.Italic, marker.Underline, marker.FontFamily, marker.Strikethrough, marker.BackgroundColor,
                    marker.UnderlineStyle, marker.StrikethroughStyle, marker.Baseline),
                indent.FirstLineOffset, textPosition: indent.ContinuationLineOffset);
        }

        /// <summary>The tab stops of a paragraph, measured from the edge of the text. Scaled text keeps them, as in PowerPoint.</summary>
        private static OfficeTextTabStops CreateTabStops(PowerPointEffectiveParagraphStyle style, PowerPointShapeBoundsMapping mapping) {
            var stops = new SortedDictionary<double, OfficeTextTabStop>();
            foreach ((double position, string? alignment) in style.TabStops.Take(PowerPointParagraph.MaximumTabStops)) {
                if (position < 0D) continue;
                double at = mapping.MapHorizontalLength(position);
                stops[at] = new OfficeTextTabStop(at, alignment switch {
                    "ctr" => OfficeTextTabAlignment.Center,
                    "r" => OfficeTextTabAlignment.Right,
                    "dec" => OfficeTextTabAlignment.Character,
                    _ => OfficeTextTabAlignment.Left
                });
            }
            // The left margin is a stop for the text of a hanging first line.
            double margin = mapping.MapHorizontalLength(style.LeftMarginPoints);
            if (style.FirstLineIndentPoints < 0D && margin > 0D && !stops.ContainsKey(margin)) stops[margin] = new OfficeTextTabStop(margin);
            return new OfficeTextTabStops(stops.Values.ToList(), Math.Max(0.1D, mapping.MapHorizontalLength(style.DefaultTabPoints))).ForSlideText(style.RightToLeft);
        }

        private static OfficeRichTextParagraph CreateRenderedParagraph(IReadOnlyList<OfficeRichTextRun> runs, OfficeTextParagraphLabel? label,
            OfficeAlignment alignment, OfficeLineSpacing spacing, OfficeTextParagraphIndent indent,
            OfficeRichTextHyphenation? softHyphens, double? baselineRatio,
            Func<string, CancellationToken, IReadOnlyList<int>>? wordBreaks, OfficeTextTabStops? tabStops, bool hangsPunctuation, bool continues = false) {
            OfficeRichTextParagraph paragraph = label == null ? new OfficeRichTextParagraph(runs, alignment, spacing, indent: indent)
                : new OfficeRichTextParagraph(runs, label, alignment, spacing, indent: indent);
            if (tabStops != null) paragraph = paragraph.WithTabStops(tabStops);
            // Rounding each line up to a whole point would push every following line of a slide down.
            paragraph.KeepsFractionalAdvances = true;
            // Lines also end inside a word, such as after a hyphen, but not where only the style changes.
            paragraph.KeepsStyledWords = true;
            paragraph.WordBreaks = wordBreaks;
            paragraph.HangsPunctuation = hangsPunctuation;
            paragraph.Hyphenation = softHyphens;
            paragraph.BaselineRatio = baselineRatio;
            paragraph.ContinuesInNextRegion = continues;
            return paragraph;
        }

        private static bool ShouldRenderParagraphRichText(IReadOnlyList<OfficeRichTextRun> runs, string? marker) =>
            !string.IsNullOrEmpty(marker) || ShouldRenderRichText(runs);

        private static List<OfficeRichTextRun> CreateParagraphRichTextRuns(
            PowerPointTextBox textBox,
            PowerPointParagraph paragraph,
            OfficeXmlNode colorScheme,
            PowerPointShapeBoundsMapping mapping, string? defaultFontFamily, CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            IReadOnlyList<PowerPointParagraphInline> inlineNodes = paragraph.ShownInlineNodes;
            var richRuns = new List<OfficeRichTextRun>();

            for (int i = 0; i < inlineNodes.Count; i++) {
                cancellationToken.ThrowIfCancellationRequested();
                PowerPointParagraphInline inline = inlineNodes[i];
                if (!string.IsNullOrEmpty(inline.Text)) {
                    richRuns.AddRange(CreateEffectiveTextRuns(inline.Text, inline.Run, textBox, paragraph, colorScheme, mapping, defaultFontFamily, cancellationToken, inline.IsEquation));
                }
            }

            return richRuns;
        }

        private static string CreateParagraphPlainText(PowerPointParagraph paragraph, string? marker) {
            string text = string.Concat(paragraph.ShownInlineNodes.Select(node =>
                node.Run == null ? node.Text : ResolvePowerPointDisplayText(node.Text, node.Run, paragraph)));
            return string.IsNullOrEmpty(marker) ? text : marker + text;
        }

        private static OfficeFontInfo ResolveParagraphFont(PowerPointTextBox textBox, PowerPointParagraph paragraph, PowerPointShapeBoundsMapping mapping, string? defaultFontFamily) {
            PowerPointEffectiveRunStyle effective = ResolveParagraphStyle(paragraph, textBox);
            return new OfficeFontInfo(effective.FontName ?? ResolveTextBoxFallbackFont(textBox, defaultFontFamily),
                mapping.MapFontSize(effective.FontSizePoints ?? PowerPointTextDefaults.DefaultFontSizePoints),
                ResolveEffectiveFontStyle(effective, false, false));
        }

        private static OfficeFontStyle ResolveEffectiveFontStyle(PowerPointEffectiveRunStyle effective, bool fallbackBold, bool fallbackItalic) {
            OfficeFontStyle style = OfficeFontStyle.Regular;
            if (effective.Bold ?? fallbackBold) style |= OfficeFontStyle.Bold;
            if (effective.Italic ?? fallbackItalic) style |= OfficeFontStyle.Italic;
            if (effective.UnderlineStyle is { } underline && underline != PowerPointUnderlineStyle.None) style |= OfficeFontStyle.Underline;
            if (effective.StrikeStyle is { } strike && strike != OfficeTextDecorationStyle.None) style |= OfficeFontStyle.Strikethrough;
            return style;
        }

        private static OfficeColor ResolveParagraphTextColor(PowerPointTextBox textBox, PowerPointParagraph paragraph, OfficeXmlNode colorScheme) {
            PowerPointTextRun? firstRun = paragraph.ShownInlineNodes.FirstOrDefault(node => node.Run != null && !string.IsNullOrEmpty(node.Text))?.Run
                ?? paragraph.ShownInlineNodes.FirstOrDefault(node => node.Run != null)?.Run;
            return ResolveTextRunColor(firstRun, textBox, colorScheme, paragraph);
        }

        private static double EstimateParagraphTextHeight(string text, OfficeFontInfo font, double lineHeight, double textWidth, OfficeTextParagraphIndent indent, out double paintedHeight, Func<string?, double, string?, OfficeFontStyle, double>? styledMeasure = null) =>
            EstimateParagraphTextHeight(text, font, lineHeight, textWidth, indent, out paintedHeight, out _, out _, styledMeasure);

        private static double EstimateParagraphTextHeight(string text, OfficeFontInfo font, double lineHeight, double textWidth, OfficeTextParagraphIndent indent,
            out double paintedHeight, out double measuredWidth, out bool clipped, Func<string?, double, string?, OfficeFontStyle, double>? styledMeasure,
            CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            styledMeasure ??= OfficeDrawingTextLayout.CreateMetrics(null).MeasureText;
            double Measure(string? value, double size) {
                cancellationToken.ThrowIfCancellationRequested();
                return styledMeasure(value, size, font.FamilyName, font.Style);
            }
            OfficeTextBlockLayout layout = OfficeTextLayoutEngine.LayoutTextBlock(
                text,
                font.Size,
                textWidth,
                double.MaxValue,
                OfficeDrawingTextLayout.ResolveLineHeightFactor(lineHeight, font.Size),
                Math.Min(6D, font.Size),
                Measure,
                wrap: true,
                paragraphIndent: indent);
            cancellationToken.ThrowIfCancellationRequested();
            paintedHeight = OfficeDrawingTextLayout.PaintedHeight(layout);
            measuredWidth = layout.Width;
            clipped = layout.Clipped;
            return Math.Max(lineHeight, layout.Height);
        }

        private static double EstimateParagraphRichTextHeight(IReadOnlyList<OfficeRichTextRun> runs, double maxFontSize, double lineHeight, double textWidth, OfficeTextParagraphIndent indent, out double paintedHeight,
            Func<string?, double, string?, OfficeFontStyle, double> measure) =>
            EstimateParagraphRichTextHeight(runs, maxFontSize, lineHeight, textWidth, indent, out paintedHeight, out _, out _, measure);

        private static double EstimateParagraphRichTextHeight(IReadOnlyList<OfficeRichTextRun> runs, double maxFontSize, double lineHeight, double textWidth, OfficeTextParagraphIndent indent,
            out double paintedHeight, out double measuredWidth, out bool clipped, Func<string?, double, string?, OfficeFontStyle, double> measure,
            CancellationToken cancellationToken = default) {
            OfficeRichTextBlockLayout layout = OfficeTextLayoutEngine.LayoutStyledRichTextBlock(
                runs, textWidth, double.MaxValue, OfficeDrawingTextLayout.ResolveLineHeightFactor(lineHeight, maxFontSize),
                measure, wrap: true, minimumFontSize: Math.Min(6D, maxFontSize), paragraphIndent: indent,
                cancellationToken: cancellationToken);
            paintedHeight = OfficeDrawingTextLayout.PaintedHeight(layout);
            measuredWidth = layout.Width;
            clipped = layout.Clipped;
            return Math.Max(lineHeight, layout.Height);
        }

        private static double ResolveTextBoxVerticalOffset(OfficeTextVerticalAlignment? alignment, double textHeight, double flowHeight) {
            double extraHeight = Math.Max(0D, textHeight - flowHeight);
            if (alignment == OfficeTextVerticalAlignment.Center) {
                return extraHeight / 2D;
            }

            if (alignment == OfficeTextVerticalAlignment.Bottom) {
                return extraHeight;
            }

            return 0D;
        }

        private readonly struct PowerPointParagraphDrawing {
            internal PowerPointParagraphDrawing(
                string text,
                IReadOnlyList<OfficeRichTextRun> richRuns,
                OfficeFontInfo font,
                OfficeColor color,
                OfficeAlignment alignment,
                OfficeTextParagraphIndent indent,
                double lineHeight,
                double height,
                double paintedHeight,
                double spaceBefore,
                double spaceAfter,
                double measuredWidth = 0D,
                bool clipped = false,
                bool absoluteLineHeight = false,
                OfficeLineSpacing? lineSpacing = null,
                OfficeTextParagraphLabel? label = null,
                IReadOnlyList<OfficeRichTextLine>? lines = null,
                bool continues = false,
                OfficeRichTextHyphenation? softHyphens = null,
                double? baselineRatio = null,
                Func<string, CancellationToken, IReadOnlyList<int>>? wordBreaks = null, double unusedBelow = 0D, OfficeTextTabStops? tabStops = null, bool hangsPunctuation = false, double rightMargin = 0D) {
                Text = text;
                RichRuns = richRuns;
                Font = font;
                Color = color;
                Alignment = alignment;
                Indent = indent;
                LineHeight = lineHeight;
                Height = height;
                PaintedHeight = paintedHeight;
                SpaceBefore = spaceBefore;
                SpaceAfter = spaceAfter;
                MeasuredWidth = measuredWidth;
                Clipped = clipped;
                AbsoluteLineHeight = absoluteLineHeight;
                LineSpacing = lineSpacing;
                Label = label;
                Lines = lines ?? Array.Empty<OfficeRichTextLine>();
                Continues = continues;
                SoftHyphens = softHyphens;
                BaselineRatio = baselineRatio;
                WordBreaks = wordBreaks;
                UnusedBelow = unusedBelow;
                TabStops = tabStops;
                HangsPunctuation = hangsPunctuation;
                RightMargin = rightMargin;
            }

            internal string Text { get; }

            internal IReadOnlyList<OfficeRichTextRun> RichRuns { get; }

            internal bool HasContent => Text.Length > 0 || RichRuns.Any(run => run.Text.Length > 0);

            /// <summary>A list marker placed apart from the text, which starts at the left margin.</summary>
            internal OfficeTextParagraphLabel? Label { get; }

            internal OfficeFontInfo Font { get; }

            internal OfficeColor Color { get; }

            internal OfficeAlignment Alignment { get; }

            internal OfficeTextParagraphIndent Indent { get; }

            internal double LineHeight { get; }

            internal bool AbsoluteLineHeight { get; }

            /// <summary>Spacing of text laid out as one paragraph; null for text past the shared layout limits.</summary>
            internal OfficeLineSpacing? LineSpacing { get; }

            /// <summary>The measured lines of text laid out as one paragraph.</summary>
            internal IReadOnlyList<OfficeRichTextLine> Lines { get; }

            /// <summary>Whether the paragraph goes on in the next column.</summary>
            internal bool Continues { get; }

            /// <summary>Where the soft hyphens of the text were.</summary>
            internal OfficeRichTextHyphenation? SoftHyphens { get; }

            /// <summary>Where the baseline is in the height of a line, when that is not the usual place.</summary>
            internal double? BaselineRatio { get; }

            /// <summary>Where a line of the paragraph can end inside a word.</summary>
            internal Func<string, CancellationToken, IReadOnlyList<int>>? WordBreaks { get; }

            internal double Height { get; }

            internal double PaintedHeight { get; }

            /// <summary>The room that wide spacing leaves below the letters of a line. The last line of a text does not take it.</summary>
            internal double UnusedBelow { get; }

            /// <summary>Tab stops of text that has tabs.</summary>
            internal OfficeTextTabStops? TabStops { get; }

            /// <summary>Whether a comma or full stop may reach over the end of a line.</summary>
            internal bool HangsPunctuation { get; }

            /// <summary>How far before the edge of the text its lines end.</summary>
            internal double RightMargin { get; }

            internal double MeasuredWidth { get; }

            internal bool Clipped { get; }

            internal double SpaceBefore { get; }

            internal double SpaceAfter { get; }

            internal double TotalHeight => SpaceBefore + Height + SpaceAfter;

            internal static PowerPointParagraphDrawing FromText(
                string text,
                OfficeFontInfo font,
                OfficeColor color,
                OfficeAlignment alignment,
                OfficeTextParagraphIndent indent,
                double lineHeight,
                double height,
                double paintedHeight,
                double spaceBefore, double spaceAfter, double measuredWidth, bool clipped, double rightMargin) =>
                new PowerPointParagraphDrawing(
                    text,
                    Array.Empty<OfficeRichTextRun>(),
                    font,
                    color,
                    alignment,
                    indent,
                    lineHeight,
                    height,
                    paintedHeight,
                    spaceBefore,
                    spaceAfter,
                    measuredWidth,
                    clipped, rightMargin: rightMargin);

            internal static PowerPointParagraphDrawing FromRichText(
                IReadOnlyList<OfficeRichTextRun> richRuns,
                OfficeAlignment alignment,
                OfficeTextParagraphIndent indent,
                double lineHeight,
                double height,
                double paintedHeight,
                double spaceBefore, double spaceAfter, double measuredWidth, bool clipped,
                OfficeLineSpacing? lineSpacing = null, OfficeTextParagraphLabel? label = null,
                IReadOnlyList<OfficeRichTextLine>? lines = null, bool continues = false, OfficeRichTextHyphenation? softHyphens = null,
                double? baselineRatio = null, Func<string, CancellationToken, IReadOnlyList<int>>? wordBreaks = null,
                double unusedBelow = 0D, OfficeTextTabStops? tabStops = null, bool hangsPunctuation = false, double rightMargin = 0D) =>
                new PowerPointParagraphDrawing(
                    string.Empty,
                    richRuns,
                    OfficeFontInfo.Default,
                    OfficeColor.Black,
                    alignment,
                    indent,
                    lineHeight,
                    height,
                    paintedHeight,
                    spaceBefore,
                    spaceAfter,
                    measuredWidth,
                    clipped,
                    lineSpacing: lineSpacing,
                    label: label,
                    lines: lines,
                    continues: continues,
                    softHyphens: softHyphens,
                    baselineRatio: baselineRatio,
                    wordBreaks: wordBreaks,
                    unusedBelow: unusedBelow, tabStops: tabStops, hangsPunctuation: hangsPunctuation, rightMargin: rightMargin);
        }
    }
}
