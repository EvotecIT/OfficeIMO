using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    /// <summary>
    /// Visual positions of one line's words and gaps, indexed in logical order.
    /// Each word's glyphs are already ordered by the text shaper.
    /// </summary>
    private sealed class BidiLineLayout {
        internal BidiLineLayout(double[] visualX, double[] gapX, double[] widths,
            PdfTextShowCommand?[]? commands, double widthAdjustment) {
            VisualX = visualX;
            GapX = gapX;
            Widths = widths;
            Commands = commands;
            WidthAdjustment = widthAdjustment;
        }

        /// <summary>Offset of each segment's text from the line start.</summary>
        internal double[] VisualX { get; }

        /// <summary>Offset of each segment's leading gap from the line start.</summary>
        internal double[] GapX { get; }

        internal double[] Widths { get; }
        internal PdfTextShowCommand?[]? Commands { get; }
        internal double WidthAdjustment { get; }
    }

    private sealed record BidiParagraphLine(int Level, byte[]? ScalarLevels = null);

    // Keep an authored paragraph's context through wraps, then apply L1 to each line.
    private static BidiParagraphLine?[] ResolveRichParagraphBidiLevels(List<List<RichSeg>> lines, int? explicitLevel) {
        var levels = new BidiParagraphLine?[lines.Count];
        if (explicitLevel.HasValue) {
            for (int start = 0; start < lines.Count;) {
                var scalars = new List<int>();
                var ranges = new List<(int Start, int End)>();
                int end = start;
                do {
                    List<RichSeg> line = lines[end++];
                    int lineStart = scalars.Count;
                    foreach (RichSeg segment in line) {
                        if (segment.LeadingSpace) scalars.Add(segment.LeadingIsTab ? '\t' : ' ');
                        AddRichBidiSegmentScalars(segment, scalars, stripOptionalBreaks: true);
                    }
                    ranges.Add((lineStart, scalars.Count));
                    if (line.Any(segment => segment.EndsWithHardBreak)) break;
                    if (line.Count > 0 && line[line.Count - 1].EndsWithTextSeparator) scalars.Add(' ');
                } while (end < lines.Count);

                OfficeUnicodeBidi.Paragraph paragraph = OfficeUnicodeBidi.Resolve(scalars.ToArray(), explicitLevel);
                for (int index = start; index < end; index++) {
                    (int lineStart, int lineEnd) = ranges[index - start];
                    levels[index] = new BidiParagraphLine(explicitLevel.Value, paragraph.GetLineLevels(lineStart, lineEnd));
                }
                start = end;
            }
            return levels;
        }

        for (int start = 0; start < lines.Count;) {
            int end = start;
            while (end + 1 < lines.Count && !lines[end].Any(segment => segment.EndsWithHardBreak)) end++;
            int? level = ResolveRichParagraphBidiLevel(lines, start, end - start + 1);
            if (level.HasValue) {
                var line = new BidiParagraphLine(level.Value);
                for (int index = start; index <= end; index++) levels[index] = line;
            }
            start = end + 1;
        }
        return levels;
    }

    // Levels for rewrapped remaining lines. When the first remaining line continues a paragraph that
    // started earlier, that paragraph keeps the level it resolved to; a level-less (left-to-right only)
    // start becomes level 0 once right-to-left text appears in the remainder.
    private static BidiParagraphLine?[] ResolveContinuedRichParagraphBidiLevels(List<List<RichSeg>> lines, int? continuedLevel, bool continues, int? explicitLevel) {
        BidiParagraphLine?[] levels = ResolveRichParagraphBidiLevels(lines, explicitLevel);
        if (!continues || explicitLevel.HasValue) return levels;
        for (int index = 0; index < lines.Count; index++) {
            levels[index] = continuedLevel is int level ? new BidiParagraphLine(level)
                : levels[index] != null ? new BidiParagraphLine(0) : null;
            if (lines[index].Any(segment => segment.EndsWithHardBreak)) break;
        }
        return levels;
    }

    // Whether the paragraph's first strong character is right-to-left. Line breaks count as spaces here,
    // so a paragraph that starts in one direction keeps it on lines after a break.
    private static bool ResolveRightToLeftParagraph(IReadOnlyList<PdfTextRun> runs) {
        bool rightToLeft = false;
        foreach (PdfTextRun run in runs) {
            if (run.InlineElement == null && OfficeUnicodeBidi.ContainsRightToLeft(run.Text)) {
                rightToLeft = true;
                break;
            }
        }
        if (!rightToLeft) return false;

        var text = new StringBuilder();
        foreach (PdfTextRun run in runs) {
            if (run.InlineElement != null) {
                text.Append('\uFFFC');
                continue;
            }
            foreach (char character in run.Text) text.Append(character is '\n' or '\r' or '\u2029' or '\u0085' ? ' ' : character);
        }
        int[] scalars = OfficeUnicodeBidi.ToScalars(text.ToString(), out _);
        return (OfficeUnicodeBidi.Resolve(scalars, paragraphLevel: null).ParagraphLevel & 1) == 1;
    }

    private static int? ResolveRichParagraphBidiLevel(List<List<RichSeg>> lines, int start, int count) {
        bool rightToLeft = false;
        int end = start + count;
        for (int index = start; index < end; index++) {
            foreach (RichSeg segment in lines[index]) {
                if (segment.InlineElement != null) continue;
                rightToLeft |= segment.TextDirection == OfficeTextDirection.RightToLeft || OfficeUnicodeBidi.ContainsRightToLeft(segment.Text);
            }
        }
        if (!rightToLeft) return null;

        // The common LTR path needs no concatenated text; Core still owns RTL paragraph resolution.
        var text = new StringBuilder();
        for (int index = start; index < end; index++) {
            List<RichSeg> line = lines[index];
            foreach (RichSeg segment in line) {
                if (segment.InlineElement != null) {
                    text.Append('￼');
                    continue;
                }
                if (segment.LeadingSpace) text.Append(' ');
                text.Append(segment.Text);
            }
        }
        int[] scalars = OfficeUnicodeBidi.ToScalars(text.ToString(), out _);
        return OfficeUnicodeBidi.Resolve(scalars, paragraphLevel: null).ParagraphLevel;
    }

    private static bool CanReorderRichBidiLine(List<RichSeg> segments, bool reorderTabs = false) {
        foreach (RichSeg segment in segments) {
            // Tab stops and inline objects keep logical placement. In right-to-left content, tab stops count from the right edge.
            if (segment.InlineElement != null || !reorderTabs && (segment.LeadingIsTab || segment.LeadingTabLeader != PdfTabLeaderStyle.None)) return false;
        }
        return segments.Count != 0;
    }

    private static void AddRichBidiSegmentScalars(RichSeg segment, List<int> scalars, bool stripOptionalBreaks) {
        if (segment.InlineElement != null) {
            scalars.Add('\uFFFC');
            return;
        }
        string text = stripOptionalBreaks ? WithoutOptionalBreaks(segment.Text) : segment.Text;
        int[] values = OfficeUnicodeBidi.ToScalars(text, out _);
        if (segment.TextDirection == OfficeTextDirection.RightToLeft && !OfficeUnicodeBidi.ContainsRightToLeft(text)) {
            // An explicit right-to-left run without strong characters reads as RTL text.
            for (int index = 0; index < values.Length; index++) values[index] = 0x200F;
        }
        scalars.AddRange(values);
    }

    private static byte[] ResolveRichBidiLineLevels(List<RichSeg> segments, BidiParagraphLine line, bool stripOptionalBreaks,
        out int[] gapIndex, out int[] textStart, out int[] textEnd) {
        var scalars = new List<int>();
        gapIndex = new int[segments.Count];
        textStart = new int[segments.Count];
        textEnd = new int[segments.Count];
        for (int index = 0; index < segments.Count; index++) {
            RichSeg segment = segments[index];
            gapIndex[index] = -1;
            if (segment.LeadingSpace) {
                gapIndex[index] = scalars.Count;
                scalars.Add(segment.LeadingIsTab ? '\t' : ' ');
            }
            textStart[index] = scalars.Count;
            AddRichBidiSegmentScalars(segment, scalars, stripOptionalBreaks);
            textEnd[index] = scalars.Count;
        }

        return line.ScalarLevels is { } resolved && resolved.Length == scalars.Count ? resolved
            : OfficeUnicodeBidi.Resolve(scalars.ToArray(), line.Level).GetLineLevels(0, scalars.Count);
    }

    // L2 can place another style between two visual pieces of the same segment.
    // Split only those segments, keeping their parts in logical order for PDF text extraction.
    private static List<RichSeg> SplitInterleavedBidiSegments(List<RichSeg> segments, BidiParagraphLine? line,
        bool retainGlyphLevels, PdfCreateOptions options, bool reorderTabs) {
        if (!retainGlyphLevels || line == null || segments.Count < 2 || !CanReorderRichBidiLine(segments, reorderTabs)) return segments;
        byte[] levels = ResolveRichBidiLineLevels(segments, line, true,
            out _, out int[] starts, out int[] ends);
        int[] visualOrder = OfficeUnicodeBidi.ReorderLine(levels);
        var visualPositions = new int[visualOrder.Length];
        for (int position = 0; position < visualOrder.Length; position++) visualPositions[visualOrder[position]] = position;

        List<RichSeg>? result = null;
        for (int index = 0; index < segments.Count; index++) {
            RichSeg segment = segments[index];
            int minimum = int.MaxValue;
            int maximum = int.MinValue;
            for (int position = starts[index]; position < ends[index]; position++) {
                minimum = Math.Min(minimum, visualPositions[position]);
                maximum = Math.Max(maximum, visualPositions[position]);
            }
            if (ends[index] - starts[index] < 2 || maximum - minimum + 1 == ends[index] - starts[index] ||
                segment.PreservesPaintedGlyphs || segment.TextDirection != OfficeTextDirection.Auto) {
                result?.Add(segment);
                continue;
            }

            if (result == null) {
                result = new List<RichSeg>(segments.Count + 1);
                for (int previous = 0; previous < index; previous++) result.Add(segments[previous]);
            }
            OfficeUnicodeBidi.ToScalars(segment.Text, out int[] utf16Starts);
            if (utf16Starts.Length != ends[index] - starts[index])
                utf16Starts = Array.FindAll(utf16Starts, offset => segment.Text[offset] != '\u200B');
            int start = starts[index];
            for (int end = start + 1; end <= ends[index]; end++) {
                bool last = end == ends[index];
                if (!last && levels[end] == levels[start]) continue;
                int utf16Start = start == starts[index] ? 0 : utf16Starts[start - starts[index]];
                int utf16End = last ? segment.Text.Length : utf16Starts[end - starts[index]];
                result.Add(segment.WithBidiPaintSlice(segment.Text.Substring(utf16Start, utf16End - utf16Start),
                    start == starts[index], last, options));
                start = end;
            }
        }
        return result ?? segments;
    }

    // Positioning a line right-to-left in the content stream looks like repeated
    // line breaks to some extractors. Emit increasing x coordinates only when
    // ToUnicode can recover every source letter from its visual glyph.
    private static PdfTextShowCommand[]? GetVisualRtlCommands(List<RichSeg> segments, BidiLineLayout layout, PdfCreateOptions options) {
        if (segments.Count < 2 || !CanReorderRichBidiLine(segments) || options.TextShapingProviderSnapshot != null) return null;
        for (int i = 0; i < segments.Count; i++) {
            var word = segments[i];
            if (word.Text.Length == 0 || word.IsLineBoxStrut || word.ReplacementText != null || word.PreservesPaintedGlyphs ||
                word.FormField != null || word.LayoutAnchor != null || word.LeadingIsTab || word.LeadingTabLeader != PdfTabLeaderStyle.None ||
                word.LeadingUnderlineStyle != OfficeTextDecorationStyle.None ||
                word.LeadingStrikethroughStyle != OfficeTextDecorationStyle.None || word.LeadingSpace != (i != 0) ||
                i > 0 && (word.LeadingSpaceCount != 1 || layout.VisualX[i] >= layout.VisualX[i - 1])) return null;
            foreach (char letter in word.Text) {
                if (OfficeUnicodeTextData.GetBidiClass(letter) is not (OfficeBidiClass.R or OfficeBidiClass.AL) ||
                    !char.IsLetter(letter)) return null;
            }
        }
        var commands = new PdfTextShowCommand[segments.Count];
        for (int i = 0; i < segments.Count; i++) {
            var word = segments[i];
            var command = layout.Commands?[i] ?? EncodeRichSegmentText(word, options, null, null);
            if (command.ActualText != null || command.LogicalGlyphs is not { } glyphs ||
                glyphs.Count != word.Text.Length || command.Pinner is not PdfGlyphTextPins pins ||
                !PdfExternalTextShaper.IsReversedLogicalRun(word.Text, glyphs)) return null;
            foreach (var glyph in glyphs) {
                if (glyph.UnicodeText.Length != 1 || !pins.CanMapDirectionalLetter(glyph.GlyphId, glyph.UnicodeText)) return null;
            }
            commands[i] = command.ForDirectionalLetters(pins);
        }
        return commands;
    }

    private static string? GetReorderedLineActualText(List<RichSeg> segments) {
        var text = new StringBuilder();
        foreach (RichSeg segment in segments) {
            if (segment.InlineElement != null || segment.Uri != null || segment.DestinationName != null ||
                segment.PreservesPaintedGlyphs) return null;
            if (segment.LeadingSpace) text.Append(' ', segment.LeadingSpaceCount);
            text.Append(segment.ReplacementText ?? segment.Text);
        }
        if (segments.Any(segment => segment.EndsWithTextSeparator)) text.Append(' ');
        return text.Length == 0 ? null : WithoutOptionalBreaks(text.ToString());
    }

    private static BidiLineLayout? CreateBidiLineLayout(List<RichSeg> segments, BidiParagraphLine line, double wordSpacing,
        bool authoredDirection, PdfCreateOptions options, bool reorderTabs) {
        if (segments.Count == 0) return null;
        bool anchoredLine = !CanReorderRichBidiLine(segments, reorderTabs);
        byte[] levels = ResolveRichBidiLineLevels(segments, line, true,
            out int[] gapIndex, out int[] textStart, out int[] textEnd);

        // Items alternate gap/text in logical order; a word takes its lowest character level.
        var itemLevels = new List<int>();
        var itemSegment = new List<int>();
        var itemIsGap = new List<bool>();
        for (int index = 0; index < segments.Count; index++) {
            if (gapIndex[index] >= 0) {
                itemLevels.Add(levels[gapIndex[index]]);
                itemSegment.Add(index);
                itemIsGap.Add(true);
            }
            // Spaces kept as a segment of their own have no text. They stay with what comes before them instead of parting the words around them.
            int level = textEnd[index] > textStart[index] ? int.MaxValue : itemLevels.Count > 0 ? itemLevels[itemLevels.Count - 1] : line.Level;
            for (int position = textStart[index]; position < textEnd[index]; position++) level = Math.Min(level, levels[position]);
            itemLevels.Add(level);
            itemSegment.Add(index);
            itemIsGap.Add(false);
        }

        int[] visualOrder = anchoredLine ? Enumerable.Range(0, itemLevels.Count).ToArray()
            : OfficeUnicodeBidi.ReorderItems(itemLevels);
        bool reordered = false;
        for (int index = 0; index < visualOrder.Length; index++) reordered |= visualOrder[index] != index;
        PdfTextShowCommand?[]? commands = null;
        for (int index = 0; index < segments.Count; index++) {
            RichSeg segment = segments[index];
            if (segment.InlineElement != null || segment.TextDirection != OfficeTextDirection.Auto || segment.PreservesPaintedGlyphs) continue;
            int start = textStart[index];
            int end = textEnd[index];
            bool hasOddLevel = false;
            bool hasEvenLevel = false;
            for (int position = start; position < end; position++) {
                if ((levels[position] & 1) == 1) hasOddLevel = true;
                else hasEvenLevel = true;
            }
            // Automatic, wholly RTL segments already use their own directional shaper.
            if (!hasOddLevel || !authoredDirection && !hasEvenLevel) continue;
            var slice = new byte[end - start];
            Array.Copy(levels, start, slice, 0, slice.Length);
            if (!authoredDirection && MatchesStandaloneBidiLevels(segment.Text, slice)) continue;
            commands ??= new PdfTextShowCommand?[segments.Count];
            commands[index] = EncodeRichSegmentText(segment, options, slice, line.Level).WithJustificationAdvancesOf(segment.KerningCommand);
        }
        if (!reordered && commands == null) return null;

        var visualX = new double[segments.Count];
        var gapX = new double[segments.Count];
        var widths = new double[segments.Count];
        double widthAdjustment = 0D;
        double x = 0D;
        foreach (int item in visualOrder) {
            RichSeg segment = segments[itemSegment[item]];
            if (itemIsGap[item]) {
                gapX[itemSegment[item]] = x;
                x += segment.LeadingAdvance + (segment.LeadingSpaceIsExpandable ? wordSpacing * segment.LeadingSpaceCount : 0D);
            } else {
                int index = itemSegment[item];
                double originalWidth = GetRichSegmentWidth(segment);
                double width = commands?[index] is { } command
                    ? MeasureEncodedRichTextWidth(command, EffectiveRichFontSize(segment.FontSize, segment.Baseline),
                        segment.HorizontalTextScaling, segment.CharacterSpacing) : originalWidth;
                visualX[index] = x;
                widths[index] = width;
                widthAdjustment += width - originalWidth;
                x += width;
            }
        }
        return new BidiLineLayout(visualX, gapX, widths, commands, widthAdjustment);
    }

    // Keep the normal scalar emission path when the paragraph adds no directional context.
    private static bool MatchesStandaloneBidiLevels(string text, byte[] levels) {
        int[] scalars = OfficeUnicodeBidi.ToScalars(WithoutOptionalBreaks(text), out _);
        byte[] standalone = OfficeUnicodeBidi.Resolve(scalars, paragraphLevel: null).GetLineLevels(0, scalars.Length);
        if (!levels.AsSpan().SequenceEqual(standalone)) return false;
        for (int index = 0; index < scalars.Length; index++) {
            int scalar = scalars[index];
            if (PdfUnicodeScalarTextShaper.GetPaintedScalar(scalar, levels, index) != scalar)
                return false;
        }
        return true;
    }
}
