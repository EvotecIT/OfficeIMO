using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    /// <summary>
    /// Visual positions of one line's words under the Unicode Bidirectional Algorithm. Words and
    /// their leading gaps stay in logical content order (reading order, tagging and ActualText);
    /// only their x offsets follow the visual order. Each word's glyphs are already ordered by the
    /// text shaper.
    /// </summary>
    private sealed class BidiLineLayout {
        internal BidiLineLayout(double[] visualX, double[] gapX, byte[]?[]? glyphLevels) {
            VisualX = visualX;
            GapX = gapX;
            GlyphLevels = glyphLevels;
        }

        /// <summary>Offset of each segment's text from the line start.</summary>
        internal double[] VisualX { get; }

        /// <summary>Offset of each segment's leading gap from the line start.</summary>
        internal double[] GapX { get; }

        internal byte[]?[]? GlyphLevels { get; }
    }

    // The paragraph level (P2–P3) of a rich paragraph with right-to-left text, else null.
    private static int?[] ResolveRichParagraphBidiLevels(List<List<RichSeg>> lines, int? explicitLevel) {
        var levels = new int?[lines.Count];
        if (explicitLevel.HasValue) {
            for (int index = 0; index < levels.Length; index++) levels[index] = explicitLevel;
            return levels;
        }

        for (int start = 0; start < lines.Count;) {
            int end = start;
            while (end + 1 < lines.Count && !lines[end].Any(segment => segment.EndsWithHardBreak)) end++;
            int? level = ResolveRichParagraphBidiLevel(lines, start, end - start + 1);
            for (int index = start; index <= end; index++) levels[index] = level;
            start = end + 1;
        }
        return levels;
    }

    // Levels for rewrapped remaining lines. When the first remaining line continues a paragraph that
    // started earlier, that paragraph keeps the level it resolved to; a level-less (left-to-right only)
    // start becomes level 0 once right-to-left text appears in the remainder.
    private static int?[] ResolveContinuedRichParagraphBidiLevels(List<List<RichSeg>> lines, int? continuedLevel, bool continues, int? explicitLevel) {
        int?[] levels = ResolveRichParagraphBidiLevels(lines, explicitLevel);
        if (!continues || explicitLevel.HasValue) return levels;
        for (int index = 0; index < lines.Count; index++) {
            levels[index] = continuedLevel ?? (levels[index].HasValue ? 0 : null);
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

    private static BidiLineLayout? CreateBidiLineLayout(List<RichSeg> segments, int paragraphLevel, double wordSpacing, bool retainGlyphLevels) {
        if (segments.Count == 0) return null;
        foreach (RichSeg segment in segments) {
            // Tab stops and inline objects keep logical placement.
            if (segment.InlineElement != null || segment.LeadingIsTab || segment.LeadingTabLeader != PdfTabLeaderStyle.None) return null;
        }

        var scalars = new List<int>();
        var gapIndex = new int[segments.Count];
        var textStart = new int[segments.Count];
        var textEnd = new int[segments.Count];
        for (int index = 0; index < segments.Count; index++) {
            RichSeg segment = segments[index];
            gapIndex[index] = -1;
            if (segment.LeadingSpace) {
                gapIndex[index] = scalars.Count;
                scalars.Add(' ');
            }
            textStart[index] = scalars.Count;
            string text = retainGlyphLevels ? WithoutOptionalBreaks(segment.Text) : segment.Text;
            scalars.AddRange(OfficeUnicodeBidi.ToScalars(text, out _));
            if (segment.TextDirection == OfficeTextDirection.RightToLeft && segment.Text.Length > 0 && !OfficeUnicodeBidi.ContainsRightToLeft(segment.Text)) {
                // An explicit right-to-left run without strong characters reads as RTL text.
                for (int position = textStart[index]; position < scalars.Count; position++) scalars[position] = 0x200F;
            }
            textEnd[index] = scalars.Count;
        }

        OfficeUnicodeBidi.Paragraph paragraph = OfficeUnicodeBidi.Resolve(scalars.ToArray(), paragraphLevel);
        byte[] levels = paragraph.GetLineLevels(0, scalars.Count);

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
            int level = textEnd[index] > textStart[index] ? int.MaxValue : paragraph.ParagraphLevel;
            for (int position = textStart[index]; position < textEnd[index]; position++) level = Math.Min(level, levels[position]);
            itemLevels.Add(level);
            itemSegment.Add(index);
            itemIsGap.Add(false);
        }

        int[] visualOrder = OfficeUnicodeBidi.ReorderItems(itemLevels);
        bool reordered = false;
        for (int index = 0; index < visualOrder.Length; index++) reordered |= visualOrder[index] != index;
        byte[]?[]? glyphLevels = null;
        if (retainGlyphLevels) {
            for (int index = 0; index < segments.Count; index++) {
                RichSeg segment = segments[index];
                if (segment.TextDirection != OfficeTextDirection.Auto || segment.PreservesPaintedGlyphs) continue;
                int start = textStart[index];
                int end = textEnd[index];
                bool hasOddLevel = false;
                for (int position = start; position < end; position++) hasOddLevel |= (levels[position] & 1) != 0;
                if (!hasOddLevel) continue;
                glyphLevels ??= new byte[segments.Count][];
                var slice = new byte[end - start];
                Array.Copy(levels, start, slice, 0, slice.Length);
                glyphLevels[index] = slice;
            }
        }
        if (!reordered && glyphLevels == null) return null;

        var visualX = new double[segments.Count];
        var gapX = new double[segments.Count];
        double x = 0D;
        foreach (int item in visualOrder) {
            RichSeg segment = segments[itemSegment[item]];
            if (itemIsGap[item]) {
                gapX[itemSegment[item]] = x;
                x += segment.LeadingAdvance + (segment.LeadingSpaceIsExpandable ? wordSpacing * segment.LeadingSpaceCount : 0D);
            } else {
                visualX[itemSegment[item]] = x;
                x += GetRichSegmentWidth(segment);
            }
        }
        return new BidiLineLayout(visualX, gapX, glyphLevels);
    }
}
