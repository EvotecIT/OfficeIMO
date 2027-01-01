using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    /// <summary>The height a cell's wrapped text takes at the given width in a table without a style of its own.</summary>
    internal static double MeasureTableCellTextHeight(PdfTableCell cell, double width, PdfCreateOptions options, System.Threading.CancellationToken cancellationToken) {
        var style = new PdfTableStyle();
        // Measuring must not report findings that drawing the same text reports again.
        options = options.Clone();
        TableCellLayout layout = GetTableCellLayouts(new TableBlock(new[] { new[] { cell } }, OfficeAlignment.Left, style), 0, 1)[0];
        double fontSize = options.DefaultFontSize.ToPoints(), leading = GetTableLeading(style, fontSize);
        TableCellTextLayout lines = CreateTableCellTextLayout(layout, width, GetTableRowFont(options, bold: false), fontSize, leading, options, cancellationToken: cancellationToken);
        return MeasureTableCellContentHeight(layout, lines, 0, lines.LineCount, leading, width);
    }

    private static TableCellTextLayout CreateTableCellTextLayout(TableCellLayout cell, double innerWidth, PdfStandardFont baseFont, double fontSize, double leading, PdfCreateOptions? options, double runFontSizeScale = 1D, double minimumShrinkFontSize = 0D, bool wrapOversizedNoWrap = false, RichWrapPurpose purpose = RichWrapPurpose.Layout, System.Threading.CancellationToken cancellationToken = default) {
        if (cell.SuppressEmptyLine) return CreateHiddenMarkCellLayout(cell, innerWidth, options);
        if (cell.ShrinkTextToFit && fontSize > 0D) {
            minimumShrinkFontSize = minimumShrinkFontSize > 0D ? minimumShrinkFontSize : 6D;
            TableRowTextSizing sizing = ResolveTableCellsTextSizing(new[] { cell }, fontSize,
                minimumShrinkFontSize, baseFont, options ?? new PdfCreateOptions(),
                _ => innerWidth, runFontSizeScale);
            leading *= sizing.FontSize / fontSize;
            fontSize = sizing.FontSize;
            runFontSizeScale = sizing.RunFontSizeScale;
        }
        double wrapWidth = ResolveImportedTableCellWrapWidth(cell, innerWidth, baseFont, fontSize, options, runFontSizeScale, minimumShrinkFontSize, wrapOversizedNoWrap);
        if (cell.Paragraphs.Count > 0) {
            return CreateTableCellParagraphTextLayout(ScaleTableCellParagraphsForShrink(cell.Paragraphs, runFontSizeScale, minimumShrinkFontSize), wrapWidth, GetTableCellAnchorArea(cell, innerWidth), baseFont, fontSize, leading, options, purpose, cancellationToken);
        }

        var wrap = WrapRichRunsCoreWithFirstLineOrigin(ScaleTableRunsForShrink(cell.Runs, runFontSizeScale, minimumShrinkFontSize),
            wrapWidth, fontSize, baseFont, leading, null, null, DefaultParagraphTabStopWidth, options,
            purpose: purpose, inlineRuleWidth: innerWidth, cancellationToken: cancellationToken);
        if (wrap.Lines.Count == 0) {
            wrap.Lines.Add(new System.Collections.Generic.List<RichSeg>());
        }

        while (wrap.LineHeights.Count < wrap.Lines.Count) {
            wrap.LineHeights.Add(leading);
        }

        return new TableCellTextLayout(wrap.Lines, wrap.LineHeights);
    }

    private static System.Collections.Generic.IReadOnlyList<PdfTextRun> ScaleTableRunsForShrink(System.Collections.Generic.IReadOnlyList<PdfTextRun> runs, double runFontSizeScale, double minimumShrinkFontSize) {
        if (runFontSizeScale >= 0.999D) {
            return runs;
        }

        var scaledRuns = new System.Collections.Generic.List<PdfTextRun>(runs.Count);
        foreach (PdfTextRun run in runs) {
            if (run.InlineElement != null && run.InlineElement is not PdfInlineRule) {
                scaledRuns.Add(run);
                continue;
            }

            double? scaledFontSize = ScaleTableFontSizeForShrink((run.FontSize?.ToPoints()), runFontSizeScale, minimumShrinkFontSize);

            var scaledRun = new PdfTextRun(
                run.Text,
                run.Bold,
                run.Underline,
                run.Color,
                run.Italic,
                run.Strikethrough,
                ((double?)(scaledFontSize) is double physicalLength1 ? global::OfficeIMO.OfficeLength.Points(physicalLength1) : (global::OfficeIMO.OfficeLength?)null),
                run.StandardFont,
                run.LinkUri,
                run.LinkContents,
                run.Baseline,
                run.LinkDestinationName,
                run.TabLeader,
                run.TabAlignment,
                run.BackgroundColor,
                run.FontFamily,
                run.UnderlineStyle,
                run.StrikethroughStyle,
                run.DecorationColor)
                .WithSpacingFrom(run).WithFeatureSettings(run.FeatureSettings)
                .WithTextDirection(run.TextDirection);
            if (run.ScriptLineBox.FontSize > 0D)
                scaledRun.ScriptLineBox = run.ScriptLineBox with {
                    FontSize = ScaleTableFontSizeForShrink(run.ScriptLineBox.FontSize, runFontSizeScale, minimumShrinkFontSize)!.Value
                };
            else scaledRun.ScriptLineBox = run.ScriptLineBox;
            scaledRuns.Add(run.InlineElement is PdfInlineRule rule ? PdfTextRun.Inline(rule, scaledRun) : scaledRun);
        }

        return scaledRuns.AsReadOnly();
    }

    private static double? ScaleTableFontSizeForShrink(double? fontSize, double scale, double minimum) {
        double floor = minimum > 0D ? minimum : 0.001D;
        return !fontSize.HasValue || fontSize.Value <= floor ? fontSize : Math.Max(floor, fontSize.Value * scale);
    }

    private static System.Collections.Generic.IReadOnlyList<PdfTableCellParagraph> ScaleTableCellParagraphsForShrink(System.Collections.Generic.IReadOnlyList<PdfTableCellParagraph> paragraphs, double runFontSizeScale, double minimumShrinkFontSize) {
        if (runFontSizeScale >= 0.999D) {
            return paragraphs;
        }

        var scaledParagraphs = new System.Collections.Generic.List<PdfTableCellParagraph>(paragraphs.Count);
        foreach (PdfTableCellParagraph paragraph in paragraphs) {
            scaledParagraphs.Add(new PdfTableCellParagraph(
                ScaleTableRunsForShrink(paragraph.Runs, runFontSizeScale, minimumShrinkFontSize),
                paragraph.SpacingAfter,
                paragraph.Alignment,
                paragraph.SpacingBefore,
                paragraph.LeftIndent,
                paragraph.RightIndent,
                paragraph.FirstLineIndent,
                paragraph.LineHeight,
                paragraph.DefaultTabStopWidth,
                paragraph.TabStops,
                (ScaleTableFontSizeForShrink((paragraph.FontSize?.ToPoints()), runFontSizeScale, minimumShrinkFontSize) is { } points2810874636 ? global::OfficeIMO.OfficeLength.Points(points2810874636) : (global::OfficeIMO.OfficeLength?)null),
                paragraph.LineSpacing, paragraph.WidowControl, paragraph.KeepTogether, paragraph.KeepWithNext,
                paragraph.JustificationMode, paragraph.JustifyExplicitLineBreaks, paragraph.JustifyLastLine, paragraph.UseWordJustificationSpacing, paragraph.FitText) {
                AlignJustifiedRemainderRight = paragraph.AlignJustifiedRemainderRight, IndentsFromRight = paragraph.IndentsFromRight, CompressJustifiedWordSpaces = paragraph.CompressJustifiedWordSpaces,
                AnchoredCanvas = paragraph.AnchoredCanvas, Frame = paragraph.Frame
            });
        }

        return scaledParagraphs.AsReadOnly();
    }

    private static double GetTableCellWrapWidth(double innerWidth, bool noWrap) =>
        noWrap ? TableCellNoWrapWidth : innerWidth;

    private static TableCellTextLayout CreateTableCellParagraphTextLayout(System.Collections.Generic.IReadOnlyList<PdfTableCellParagraph> paragraphs, double wrapWidth, CellAnchorArea area, PdfStandardFont baseFont, double fontSize, double leading, PdfCreateOptions? options, RichWrapPurpose purpose = RichWrapPurpose.Layout, System.Threading.CancellationToken cancellationToken = default) {
        double cellInnerWidth = area.Width;
        LayoutContext.TableCellTextExclusions? exclusions = purpose == RichWrapPurpose.Layout && wrapWidth <= cellInnerWidth &&
            paragraphs.Any(paragraph => paragraph.AnchoredCanvas != null) ? new(area, options?.UsesWord2010PictureLayout == true) : null;
        TableCellTextLayout Compose() => ComposeTableCellParagraphs(paragraphs, wrapWidth, cellInnerWidth, baseFont, fontSize, leading, options, purpose, exclusions, cancellationToken);
        TableCellTextLayout layout = Compose();
        // A drawing can rise over the paragraphs before its own, which then go around it.
        while (exclusions?.StartNextPass() == true) layout = Compose();
        return layout;
    }

    /// <summary>The hidden mark of an empty cell takes no line, but the drawings its paragraph anchors keep their room.</summary>
    private static TableCellTextLayout CreateHiddenMarkCellLayout(TableCellLayout cell, double innerWidth, PdfCreateOptions? options) {
        PdfTableCellParagraph? paragraph = cell.Paragraphs.FirstOrDefault(item => item.AnchoredCanvas != null);
        if (paragraph == null) return new TableCellTextLayout(new() { new() }, new() { 0D });
        var drawings = new LayoutContext.TableCellTextExclusions(GetTableCellAnchorArea(cell, innerWidth), options?.UsesWord2010PictureLayout == true);
        drawings.Add(paragraph, 0, paragraph.SpacingBefore.ToPoints());
        double topSpacing = paragraph.SpacingBefore.ToPoints();
        return new TableCellTextLayout(new() { new() }, new() { Math.Max(0D, drawings.Depth - topSpacing) },
            topSpacing: topSpacing, paragraphRanges: new() { new TableCellParagraphRange(paragraph, 0, 1) });
    }

    private static TableCellTextLayout ComposeTableCellParagraphs(System.Collections.Generic.IReadOnlyList<PdfTableCellParagraph> paragraphs, double wrapWidth, double cellInnerWidth, PdfStandardFont baseFont, double fontSize, double leading, PdfCreateOptions? options, RichWrapPurpose purpose, LayoutContext.TableCellTextExclusions? exclusions, System.Threading.CancellationToken cancellationToken) {
        var lines = new System.Collections.Generic.List<System.Collections.Generic.List<RichSeg>>();
        var lineHeights = new System.Collections.Generic.List<double>();
        var lineAlignments = new System.Collections.Generic.List<OfficeAlignment?>();
        var lineXOffsets = new System.Collections.Generic.List<double>();
        var lineWidths = new System.Collections.Generic.List<double>();
        var lineBoxHeights = new System.Collections.Generic.List<double>();
        var paragraphRanges = new System.Collections.Generic.List<TableCellParagraphRange>();
        double topSpacing = 0D;
        for (int paragraphIndex = 0; paragraphIndex < paragraphs.Count; paragraphIndex++) {
            PdfTableCellParagraph paragraph = paragraphs[paragraphIndex];
            PdfParagraphStyle paragraphStyle = CreateTableCellParagraphStyle(paragraph, cellInnerWidth);
            double paragraphFontSize = (paragraphStyle.FontSize?.ToPoints()) ?? fontSize;
            double paragraphLeading = paragraphStyle.LineHeight.HasValue || paragraphStyle.LayoutLineSpacing != null
                ? GetParagraphLeading(paragraphStyle, paragraphFontSize) : leading;
            var paragraphFrame = GetParagraphTextFrame(paragraphStyle, 0D, wrapWidth);
            var alignmentFrame = wrapWidth > cellInnerWidth
                ? GetParagraphTextFrame(paragraphStyle, 0D, cellInnerWidth)
                : paragraphFrame;
            // Intrinsic measurement must see natural advances; fitting happens once the cell width is resolved.
            System.Collections.Generic.IReadOnlyList<PdfTextRun> paragraphRuns = paragraph.FitText && purpose == RichWrapPurpose.Layout
                ? FitTableCellParagraphText(paragraph.Runs, alignmentFrame.FirstLineWidth, alignmentFrame.Width, baseFont, paragraphFontSize, options)
                : paragraph.Runs;
            double lineDepth = exclusions == null ? 0D : paragraph.SpacingBefore.ToPoints() + topSpacing + lineHeights.Sum();
            double drawingRise = exclusions?.Add(paragraph, paragraphIndex, lineDepth) ?? 0D;
            var wrap = WrapRichRunsCoreWithFirstLineOrigin(
                paragraphRuns,
                paragraphFrame.Width,
                paragraphFontSize,
                baseFont,
                paragraphLeading,
                paragraphFrame.FirstLineWidth,
                paragraphFrame.Width - paragraphFrame.FirstLineWidth,
                GetParagraphTabStopWidth(paragraphStyle),
                options,
                GetParagraphTabStops(paragraphStyle, wrapWidth), rowLayout: exclusions?.CreateRowLayout(paragraphFrame, lineDepth), lineSpacing: paragraphStyle.LayoutLineSpacing, purpose: purpose,
                inlineRuleWidth: alignmentFrame.Width, firstLineInlineRuleWidth: alignmentFrame.FirstLineWidth,
                wordJustificationMode: paragraphStyle.WordCompressionMode(paragraph.Alignment ?? OfficeAlignment.Left),
                cancellationToken: cancellationToken);
            if (wrap.Lines.Count == 0) {
                wrap.Lines.Add(new System.Collections.Generic.List<RichSeg>());
            }

            while (wrap.LineHeights.Count < wrap.Lines.Count) {
                wrap.LineHeights.Add(paragraphLeading);
            }

            // An indent wider than the cell leaves each letter a line of its own, which starts at the indent beyond the cell's edge.
            double beyondCell = Math.Max(0D, Math.Min(paragraph.LeftIndent.ToPoints(), MaximumSafeCellIndent) - paragraphStyle.IndentStart.ToPoints());
            if (beyondCell > 0D) {
                if (paragraphStyle.IndentsFromRight) beyondCell = -beyondCell;
                alignmentFrame = (alignmentFrame.X + beyondCell, alignmentFrame.Width, alignmentFrame.FirstLineX + beyondCell, alignmentFrame.FirstLineWidth);
            }

            // Rows beside a drawing are painted from the cell's edge, not from the paragraph's.
            foreach (List<RichSeg> line in wrap.Lines)
                if (line is RichLine { Fragments: { } fragments } row)
                    row.Fragments = fragments.Select(fragment => fragment with { Origin = fragment.Origin + alignmentFrame.X }).ToArray();

            int firstNewLineIndex = lines.Count;
            if (paragraph.SpacingBefore.ToPoints() > 0D) {
                if (lineHeights.Count > 0) {
                    lineHeights[lineHeights.Count - 1] += paragraph.SpacingBefore.ToPoints();
                } else {
                    topSpacing = paragraph.SpacingBefore.ToPoints();
                }
            }

            if (wrap.Lines.Count > 0 && wrap.Lines[0] is RichLine firstBarLine)
                firstBarLine.BarSpacingBefore = paragraph.SpacingBefore.ToPoints();
            if (wrap.Lines.Count > 0 && wrap.Lines[wrap.Lines.Count - 1] is RichLine lastBarLine)
                lastBarLine.BarSpacingAfter = paragraph.SpacingAfter.ToPoints();
            lines.AddRange(wrap.Lines);
            paragraphRanges.Add(new TableCellParagraphRange(paragraph, firstNewLineIndex, wrap.Lines.Count, drawingRise));
            lineHeights.AddRange(wrap.LineHeights);
            lineBoxHeights.AddRange(wrap.LineHeights);
            for (int lineIndex = firstNewLineIndex; lineIndex < lines.Count; lineIndex++) {
                // Distributed text stretches every line, and centers a line with nothing to stretch.
                bool distributes = paragraph.Alignment == OfficeAlignment.Distribute;
                lineAlignments.Add(!distributes ? paragraph.Alignment
                    : lines[lineIndex].Any(segment => segment.LeadingSpace && segment.LeadingSpaceIsExpandable) ? OfficeAlignment.Justify : OfficeAlignment.Center);
                bool firstParagraphLine = lineIndex == firstNewLineIndex;
                lineXOffsets.Add(firstParagraphLine ? alignmentFrame.FirstLineX : alignmentFrame.X);
                lineWidths.Add(firstParagraphLine ? alignmentFrame.FirstLineWidth : alignmentFrame.Width);
                // Only a justified line reads the policy, so other lines keep their segments.
                if (lineAlignments[lineIndex] != OfficeAlignment.Justify) continue;
                List<RichSeg> line = lines[lineIndex];
                var justification = new RichLineJustificationPolicy(paragraphStyle,
                    lineIndex == firstNewLineIndex + wrap.Lines.Count - 1, line.Any(segment => segment.EndsWithHardBreak));
                if (distributes) justification = justification with { ExplicitBreaks = true, LastLine = true };
                for (int segment = 0; segment < line.Count; segment++)
                    line[segment] = line[segment].WithJustificationPolicy(justification);
            }

            if (paragraphIndex < paragraphs.Count - 1 && lines.Count > firstNewLineIndex) {
                MarkRichLineHardBreak(lines[lines.Count - 1]);
            }

            if (paragraph.SpacingAfter.ToPoints() > 0D && lineHeights.Count > firstNewLineIndex) {
                int lastParagraphLineIndex = lineHeights.Count - 1;
                lineHeights[lastParagraphLineIndex] += paragraph.SpacingAfter.ToPoints();
            }
        }

        if (lines.Count == 0) {
            lines.Add(new System.Collections.Generic.List<RichSeg>());
            lineHeights.Add(leading);
            lineBoxHeights.Add(leading);
            lineAlignments.Add(null);
            lineXOffsets.Add(0D);
            lineWidths.Add(wrapWidth);
        }

        if (exclusions != null)
            lineHeights[lineHeights.Count - 1] += Math.Max(0D, exclusions.Depth - topSpacing - lineHeights.Sum());
        return new TableCellTextLayout(lines, lineHeights, lineAlignments, lineXOffsets, lineWidths, topSpacing, lineBoxHeights, paragraphRanges);
    }

    private const double MaximumSafeCellIndent = double.MaxValue / 8D;

    private static PdfParagraphStyle CreateTableCellParagraphStyle(PdfTableCellParagraph paragraph, double availableWidth) {
        const double minimumTextWidth = 0.001D;
        const double maximumSafeIndentMagnitude = MaximumSafeCellIndent;
        double safeWidth = double.IsNaN(availableWidth) || double.IsInfinity(availableWidth)
            ? minimumTextWidth
            : System.Math.Min(maximumSafeIndentMagnitude, System.Math.Max(minimumTextWidth, availableWidth));
        double leftIndent = System.Math.Max(-maximumSafeIndentMagnitude, System.Math.Min(paragraph.LeftIndent.ToPoints(), safeWidth - minimumTextWidth));
        double rightIndent = System.Math.Max(-maximumSafeIndentMagnitude, System.Math.Min(paragraph.RightIndent.ToPoints(), safeWidth - leftIndent - minimumTextWidth));
        double textWidth = System.Math.Max(minimumTextWidth, safeWidth - leftIndent - rightIndent);
        double firstLineIndent = System.Math.Max(-maximumSafeIndentMagnitude, System.Math.Min(paragraph.FirstLineIndent.ToPoints(), textWidth - minimumTextWidth));
        var style = new PdfParagraphStyle {
            FontSize = paragraph.FontSize,
            LayoutLineSpacing = paragraph.LineSpacing,
            LineHeight = paragraph.LineHeight,
            IndentStart = global::OfficeIMO.OfficeLength.Points(leftIndent),
            IndentEnd = global::OfficeIMO.OfficeLength.Points(rightIndent),
            FirstLineIndent = global::OfficeIMO.OfficeLength.Points(firstLineIndent),
            DefaultTabStopWidth = paragraph.DefaultTabStopWidth,
            JustificationMode = paragraph.JustificationMode,
            JustifyExplicitLineBreaks = paragraph.JustifyExplicitLineBreaks,
            JustifyLastLine = paragraph.JustifyLastLine,
            AlignJustifiedRemainderRight = paragraph.AlignJustifiedRemainderRight, IndentsFromRight = paragraph.IndentsFromRight, CompressJustifiedWordSpaces = paragraph.CompressJustifiedWordSpaces,
            UseWordJustificationSpacing = paragraph.UseWordJustificationSpacing
        };

        foreach (PdfTabStop tabStop in paragraph.TabStops) {
            style.AddTabStop(tabStop.Clone());
        }

        return style;
    }

    private static TableCellTextLayout CreateListItemTextLayout(PdfListItem item, double innerWidth, PdfStandardFont baseFont, double fontSize, double leading, PdfCreateOptions? options, PdfLineSpacing? lineSpacing,
        PdfJustificationMode? wordJustificationMode = null, System.Threading.CancellationToken cancellationToken = default) {
        var wrap = WrapRichRunsWithSpacing(item.Runs, innerWidth, fontSize, baseFont, leading, null, DefaultParagraphTabStopWidth, options, lineSpacing,
            wordJustificationMode, cancellationToken: cancellationToken);
        if (wrap.Lines.Count == 0) {
            wrap.Lines.Add(new System.Collections.Generic.List<RichSeg>());
        }

        while (wrap.LineHeights.Count < wrap.Lines.Count) {
            wrap.LineHeights.Add(leading);
        }

        return new TableCellTextLayout(wrap.Lines, wrap.LineHeights);
    }

    private static double GetRichLineHeight(System.Collections.Generic.IReadOnlyList<double> heights, int lineIndex, double fallbackLeading) =>
        lineIndex >= 0 && lineIndex < heights.Count ? heights[lineIndex] : fallbackLeading;

    private static int LimitTableCellLineCountToHeight(TableCellTextLayout lines, int startLine, int requestedLineCount, double fallbackLeading, double availableHeight, bool preservePartialLines = false) {
        int maximumLineCount = System.Math.Max(0, System.Math.Min(requestedLineCount, lines.LineCount - startLine));
        // Exact Word cell boxes can cut through a line. The render pass retains
        // its original advance, removes wholly invisible ink and applies the clip.
        if (preservePartialLines) return maximumLineCount;
        double consumedHeight = startLine == 0 ? lines.TopSpacing : 0D;
        int visibleLineCount = 0;
        for (int offset = 0; offset < maximumLineCount; offset++) {
            double lineHeight = GetRichLineHeight(lines.LineHeights, startLine + offset, fallbackLeading);
            // Paragraph spacing advances the next line; it does not make this line's box taller.
            double lineBoxHeight = GetRichLineHeight(lines.LineBoxHeights, startLine + offset, fallbackLeading);
            if (consumedHeight + lineBoxHeight > availableHeight + 0.001D) {
                break;
            }

            consumedHeight += lineHeight;
            visibleLineCount++;
        }

        return visibleLineCount;
    }

    private static double MeasureRichLinesHeight(System.Collections.Generic.IReadOnlyList<double> heights, int lineCount, double fallbackLeading) {
        double height = 0D;
        for (int index = 0; index < lineCount; index++) {
            height += GetRichLineHeight(heights, index, fallbackLeading);
        }

        return height;
    }

    /// <summary>
    /// Returns the line spacing left below the glyphs of the last visible line. Centered text ignores it,
    /// because it separates lines and would otherwise lift the text above the middle of the cell.
    /// </summary>
    private static double GetTrailingLineSpacing(PdfTableStyle style, TableCellLayout cell, TableCellTextLayout layout,
        int startLine, int lineCount, double fallbackLeading) {
        if (style.CentersCompleteLineBoxes || cell.Images.Count > 0 || cell.CheckBoxes.Count > 0 || cell.FormFields.Count > 0) return 0D;
        int last = System.Math.Min(startLine + lineCount, layout.Lines.Count) - 1;
        if (last < startLine || layout.Lines[last] is not RichLine { MinimumContentHeight: > 0D } line) return 0D;
        double advance = last < layout.LineBoxHeights.Count ? layout.LineBoxHeights[last] : fallbackLeading;
        return System.Math.Max(0D, advance - line.MinimumContentHeight);
    }

    /// <summary>Centers the visible text in the cell; content that is taller than the cell stays at the top.</summary>
    private static double GetCenteredTableCellOffset(double availableHeight, double contentHeight, double trailingLineSpacing) =>
        System.Math.Max(0D, availableHeight - contentHeight + trailingLineSpacing) / 2D;

    private static double MeasureTableCellTextHeight(TableCellTextLayout layout, int startLine, int lineCount, double fallbackLeading) {
        int available = System.Math.Max(0, layout.Lines.Count - startLine);
        int visible = System.Math.Max(0, System.Math.Min(lineCount, available));
        if (visible == 0) {
            // A cell whose text ended before this part of the row takes no line in it.
            return startLine > 0 ? 0D : fallbackLeading;
        }

        double height = startLine == 0 ? layout.TopSpacing : 0D;
        int measuredStart = System.Math.Min(startLine, layout.LineHeights.Count);
        int measuredEnd = System.Math.Min(startLine + visible, layout.LineHeights.Count);
        height += layout.LineHeightPrefix[measuredEnd] - layout.LineHeightPrefix[measuredStart];
        height += (visible - (measuredEnd - measuredStart)) * fallbackLeading;
        int last = startLine + visible - 1;
        if (layout.Lines[last] is RichLine rich) {
            double advance = last < layout.LineHeights.Count ? layout.LineHeights[last] : fallbackLeading;
            height += Math.Max(0D, rich.MinimumContentHeight - advance);
        }
        return height;
    }

}
