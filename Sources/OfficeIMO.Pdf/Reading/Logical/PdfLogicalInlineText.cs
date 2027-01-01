namespace OfficeIMO.Pdf;

/// <summary>A piece of reflowed text with one style and at most one link annotation over it.</summary>
internal readonly struct PdfLogicalInlineSegment {
    internal PdfLogicalInlineSegment(string text, PdfLogicalTextRun? run, PdfLogicalLinkAnnotation? link, PdfSelectionQuad? quad = null) {
        Text = text;
        Run = run;
        Link = link;
        Quad = quad;
    }

    internal string Text { get; }

    /// <summary>Source style run; null for the space that joins two reflowed lines.</summary>
    internal PdfLogicalTextRun? Run { get; }

    internal PdfLogicalLinkAnnotation? Link { get; }
    internal PdfSelectionQuad? Quad { get; }

    internal bool IsBold => Run?.Bold == true;

    internal bool IsItalic => Run?.Italic == true;
}

/// <summary>
/// Splits the style runs of reflowed lines where link annotations begin and end, so each link covers only the
/// text drawn under its annotation geometry.
/// </summary>
internal static class PdfLogicalInlineText {
    private const double VerticalTolerance = 2D;
    // The middle of the letters stands about this part of the font size above their baseline.
    private const double GlyphCenter = 0.4D;

    /// <summary>Projects styles and optional geometry-matched links when the runs describe the reflowed text exactly.</summary>
    internal static List<PdfLogicalInlineSegment>? SegmentAligned(string text, IReadOnlyList<PdfLogicalTextBlock> lines,
        IReadOnlyList<PdfLogicalTextRun>? bodyRuns = null, IReadOnlyList<PdfLogicalLinkAnnotation>? links = null, string? listMarker = null,
        Action<PdfLogicalLinkAnnotation, PdfSelectionQuad>? onQuadMapped = null) {
        List<PdfLogicalInlineSegment> segments;
        if (bodyRuns is null) {
            int firstLineStart = FindListBodyStart(text, lines, listMarker);
            segments = Segment(lines, links ?? Array.Empty<PdfLogicalLinkAnnotation>(), exactLinkBoundaries: true,
                firstLineStart: firstLineStart, onQuadMapped: onQuadMapped);
        } else {
            segments = new List<PdfLogicalInlineSegment>(bodyRuns.Count);
            foreach (PdfLogicalTextRun run in bodyRuns) {
                segments.Add(new PdfLogicalInlineSegment(run.Text, run, null));
            }
        }
        int offset = 0;
        foreach (PdfLogicalInlineSegment segment in segments) {
            if (segment.Text.Length > text.Length - offset ||
                string.CompareOrdinal(text, offset, segment.Text, 0, segment.Text.Length) != 0) {
                return null;
            }
            offset += segment.Text.Length;
        }
        return offset == text.Length ? segments : null;
    }

    /// <summary>Where the text of a list item begins on its first line, after the marker.</summary>
    internal static int FindListBodyStart(string text, IReadOnlyList<PdfLogicalTextBlock> lines, string? listMarker) =>
        string.IsNullOrEmpty(listMarker) || lines.Count == 0 || text.StartsWith(lines[0].Text, StringComparison.Ordinal) ? 0 :
        ContentStructureExtractor.TryParseListItemText(lines[0].Text, out string marker, out string body, out _, knownItem: true) &&
        (marker == listMarker || marker == listMarker!.TrimEnd('.', ')'))
            ? Math.Max(0, lines[0].Text.LastIndexOf(body, StringComparison.Ordinal))
            : FindTextAfterMarker(lines[0].Text, listMarker!);

    /// <summary>Tags and fonts also mark items with labels that plain text doesn't show to be one, such as "a." or "o".</summary>
    private static int FindTextAfterMarker(string line, string listMarker) {
        int index = 0;
        while (index < line.Length && char.IsWhiteSpace(line[index])) index++;
        if (string.CompareOrdinal(line, index, listMarker, 0, listMarker.Length) != 0) return 0;
        int end = index + listMarker.Length;
        if (end >= line.Length || !char.IsWhiteSpace(line[end])) return 0;
        while (end < line.Length && char.IsWhiteSpace(line[end])) end++;
        return end;
    }

    internal static bool Overlaps(PdfLogicalLinkAnnotation link, PdfLogicalTextBlock line) {
        // A link can cover the letters without their baseline, so their middle counts too.
        double center = line.BaselineY + Math.Max(VerticalTolerance, line.FontSize * GlyphCenter);
        // One as tall as text reaches the feet of the line above without covering it; a thin one runs below its letters.
        bool tall = link.Y2 - link.Y1 >= line.FontSize * 0.6D;
        bool yOverlaps = center >= link.Y1 && (tall ? center : line.BaselineY) <= link.Y2 + VerticalTolerance;
        return yOverlaps && GetHorizontalOverlap(link, line) > VerticalTolerance;
    }

    /// <summary>Whether a link lies over a part of text that doesn't run from left to right.</summary>
    private static bool OverlapsTurnedText(PdfLogicalLinkAnnotation link, PdfLogicalTextBlock line) => line.Spans.Any(span => {
        if (Math.Abs(span.RotationDegrees) <= 0.5D) return false;
        double turn = span.RotationDegrees * Math.PI / 180D, middle = span.FontSize * GlyphCenter;
        double x1 = span.X - middle * Math.Sin(turn), y1 = span.Y + middle * Math.Cos(turn);
        double x2 = x1 + span.Advance * Math.Cos(turn), y2 = y1 + span.Advance * Math.Sin(turn);
        return Math.Max(x1, x2) >= link.X1 && Math.Min(x1, x2) <= link.X2 && Math.Max(y1, y2) >= link.Y1 && Math.Min(y1, y2) <= link.Y2;
    });

    /// <summary>
    /// Finds the span of each character of the line and where the character begins and ends on the page. A space, and text
    /// that is turned or can't be found, has no span.
    /// </summary>
    internal static (PdfTextSpan? Span, double Left, double Right)[] MeasureCharacters(PdfLogicalTextBlock line) {
        string text = line.Text;
        var characters = new (PdfTextSpan? Span, double Left, double Right)[text.Length];
        int cursor = 0;
        if (line.Spans.Count == 1 && MeasurePart(line, line.Spans[0]) is { } part) return part;
        foreach (PdfTextSpan span in line.Spans) {
            if (string.IsNullOrEmpty(span.Text)) continue;
            if (!PdfLogicalTextBlock.TryFindNormalizedSpan(text, span.Text, cursor, out int start, out int end)) continue;
            cursor = end;
            if (Math.Abs(span.RotationDegrees) > 0.5D) continue;
            string spanText = span.Text;
            bool measured = PdfTextAdvanceProjection.TryGetResolvedBoundaries(span, out double[] boundaries) && boundaries.Length == spanText.Length + 1;
            if (!measured && span.LeadingTrimmedCharacterBoundaries is { } trimmed && trimmed.Length == spanText.Length + 1) (boundaries, measured) = (trimmed, true);
            int source = 0;
            for (int index = start; index < end; index++) {
                if (char.IsWhiteSpace(text[index])) continue;
                // Non-space characters of the line and the span correspond one to one (TryFindNormalizedSpan).
                while (source < spanText.Length && char.IsWhiteSpace(spanText[source])) source++;
                double share = span.Advance / Math.Max(1, end - start);
                (double left, double right) = measured && source < spanText.Length ? (boundaries[source], boundaries[source + 1]) : (share * (index - start), share * (index - start + 1));
                characters[index] = (span, span.X + left, span.X + right);
                // The two halves of a character outside the basic plane stand in one place.
                if (index > start && char.IsSurrogatePair(text, index - 1))
                    characters[index - 1] = characters[index] = (span, characters[index - 1].Left, characters[index].Right);
                source++;
            }
        }
        return characters;
    }

    // A line that holds only some words of its span: they are where its left edge says.
    private static (PdfTextSpan? Span, double Left, double Right)[]? MeasurePart(PdfLogicalTextBlock line, PdfTextSpan span) {
        string text = line.Text;
        if (text.Length == 0 || text.Length >= span.Text.Length || Math.Abs(span.RotationDegrees) > 0.5D) return null;
        double[]? boundaries = span.LeadingTrimmedCharacterBoundaries;
        if (boundaries == null && !PdfTextAdvanceProjection.TryGetResolvedBoundaries(span, out boundaries) || boundaries!.Length != span.Text.Length + 1) return null;
        int start = -1;
        for (int index = span.Text.IndexOf(text, StringComparison.Ordinal); index >= 0; index = span.Text.IndexOf(text, index + 1, StringComparison.Ordinal)) {
            if (start < 0 || Math.Abs(span.X + boundaries[index] - line.XStart) < Math.Abs(span.X + boundaries[start] - line.XStart)) start = index;
        }
        return start < 0 ? null : text.Select((character, index) => char.IsWhiteSpace(character) ? default
            : ((PdfTextSpan?)span, span.X + boundaries[start + index], span.X + boundaries[start + index + 1])).ToArray();
    }

    /// <summary>
    /// Joins the texts of consecutive lines: with a space, or without one where a word goes on in the next line.
    /// <paramref name="texts"/> holds the text of each line, empty where the line has none of its own.
    /// </summary>
    internal static string JoinLines(IReadOnlyList<PdfLogicalTextBlock> lines, IReadOnlyList<string> texts) {
        if (texts.Count == 1) return texts[0];
        var builder = new StringBuilder();
        for (int index = 0; index < texts.Count; index++) {
            if (texts[index].Length == 0) continue;
            if (builder.Length > 0) {
                PdfLineJoin join = GetJoin(lines[index - 1], texts[index - 1], lines[index], texts[index]);
                if (join == PdfLineJoin.Word) builder.Length--;
                else if (join == PdfLineJoin.Space) builder.Append(' ');
            }
            builder.Append(texts[index]);
        }
        return builder.ToString();
    }

    /// <summary>
    /// How the texts of two consecutive lines join. A text can be a part of its line, and what the line's ends say
    /// holds only for a text that reaches them.
    /// </summary>
    internal static PdfLineJoin GetJoin(PdfLogicalTextBlock line, string text, PdfLogicalTextBlock next, string nextText) {
        if (text.Length == 0 || line.NextLine == PdfLineJoin.Space) return PdfLineJoin.Space;
        string end = text.TrimEnd(), lineEnd = line.Text.TrimEnd(), start = nextText.TrimStart(), nextStart = next.Text.TrimStart();
        return (lineEnd.EndsWith(end, StringComparison.Ordinal) || end.EndsWith(lineEnd, StringComparison.Ordinal)) &&
            (nextStart.StartsWith(start, StringComparison.Ordinal) || start.StartsWith(nextStart, StringComparison.Ordinal)) ? line.NextLine : PdfLineJoin.Space;
    }

    /// <summary>Prepares the runs of the lines read so far for the runs of the next line, like <see cref="JoinLines"/>.</summary>
    internal static void JoinRuns(List<PdfLogicalTextRun> runs, PdfLineJoin join) {
        if (join == PdfLineJoin.Space) {
            runs.Add(new PdfLogicalTextRun(" ", sourceSpan: null));
        } else if (join == PdfLineJoin.Word) {
            PdfLogicalTextRun last = runs[runs.Count - 1];
            runs.RemoveAt(runs.Count - 1);
            if (last.Text.Length > 1) runs.Add(new PdfLogicalTextRun(last.Text.Substring(0, last.Text.Length - 1), last.SourceSpan));
        }
    }

    /// <summary>The text drawn under each of the page's links, or null where there is none.</summary>
    internal static string?[] GetLinkTexts(PdfLogicalPage page, CancellationToken cancellationToken) {
        var texts = new string?[page.Links.Count];
        if (texts.Length == 0) return texts;
        var indexes = new Dictionary<PdfLogicalLinkAnnotation, int>(texts.Length);
        for (int index = 0; index < texts.Length; index++) indexes[page.Links[index]] = index;
        var over = new List<PdfLogicalLinkAnnotation>();
        foreach (PdfLogicalTextBlock line in page.TextBlocks) {
            cancellationToken.ThrowIfCancellationRequested();
            over.Clear();
            foreach (PdfLogicalLinkAnnotation link in page.Links) {
                if (Overlaps(link, line)) over.Add(link);
            }
            if (over.Count == 0) continue;
            PdfLogicalLinkAnnotation? previous = null;
            foreach (PdfLogicalInlineSegment segment in Segment(new[] { line }, over, exactLinkBoundaries: true)) {
                if (segment.Link is { } link) {
                    int index = indexes[link];
                    // Styles split the text within a line; another line, or other text in between, starts a new word.
                    texts[index] += texts[index] is null || ReferenceEquals(previous, link) ? segment.Text : " " + segment.Text;
                }
                previous = segment.Link;
            }
        }
        for (int index = 0; index < texts.Length; index++) {
            string text = (texts[index] ?? string.Empty).Trim();
            texts[index] = text.Length == 0 ? null : text;
        }
        return texts;
    }

    private static double GetHorizontalOverlap(PdfLogicalLinkAnnotation link, PdfLogicalTextBlock line) =>
        Math.Min(link.X2, line.XEnd) - Math.Max(link.X1, line.XStart);

    /// <summary>
    /// Returns the segments of <paramref name="lines"/> joined like <see cref="JoinLines"/>. Adjacent segments with the same
    /// link and the same visible style are merged.
    /// </summary>
    internal static List<PdfLogicalInlineSegment> Segment(
        IReadOnlyList<PdfLogicalTextBlock> lines,
        IReadOnlyList<PdfLogicalLinkAnnotation> links,
        bool exactLinkBoundaries = false, int firstLineStart = 0,
        Action<PdfLogicalLinkAnnotation, PdfSelectionQuad>? onQuadMapped = null,
        Func<PdfLogicalTextRun, PdfLogicalTextRun, bool>? keepsApart = null,
        Func<PdfLogicalTextBlock, IReadOnlyList<PdfLogicalTextRun>>? getRuns = null) {
        var segments = new List<PdfLogicalInlineSegment>();
        for (int lineIndex = 0; lineIndex < lines.Count; lineIndex++) {
            PdfLogicalTextBlock line = lines[lineIndex];
            if (line.Text.Length == 0) continue;
            IReadOnlyList<PdfLogicalTextRun> runs = line.Runs.Count > 0
                ? getRuns?.Invoke(line) ?? line.Runs
                : new[] { new PdfLogicalTextRun(line.Text, sourceSpan: null) };
            int firstCharacter = lineIndex == 0 ? firstLineStart : 0;
            int emittedEnd = onQuadMapped is null ? 0 : Math.Min(line.Text.Length, runs.Sum(static run => run.Text.Length));
            PdfLogicalLinkAnnotation?[] owners = MapLinks(line, links, exactLinkBoundaries,
                firstCharacter, emittedEnd, onQuadMapped, out PdfSelectionQuad?[]? ownerQuads);
            if (segments.Count > 0) {
                // A link that wraps onto the next line keeps the joining space.
                PdfLogicalLinkAnnotation? previous = segments[segments.Count - 1].Link;
                JoinSegments(segments, lines[lineIndex - 1].NextLine, ReferenceEquals(previous, FirstOwner(owners)) ? previous : null);
            }

            int position = 0;
            foreach (PdfLogicalTextRun run in runs) {
                int runStart = Math.Min(position, line.Text.Length);
                int runEnd = Math.Min(runStart + run.Text.Length, line.Text.Length);
                position = runEnd;
                int pieceStart = Math.Max(runStart, firstCharacter);
                for (int index = pieceStart + 1; index <= runEnd; index++) {
                    if (index < runEnd && ReferenceEquals(owners[index], owners[pieceStart])
                        && ReferenceEquals(ownerQuads?[index], ownerQuads?[pieceStart])) continue;
                    Add(segments, new PdfLogicalInlineSegment(line.Text.Substring(pieceStart, index - pieceStart), run,
                        owners[pieceStart], ownerQuads?[pieceStart]), keepsApart);
                    pieceStart = index;
                }
            }
        }

        return segments;
    }

    /// <summary>Prepares the segments read so far for the text of the next line, which can go on in the same <paramref name="link"/>.</summary>
    internal static void JoinSegments(List<PdfLogicalInlineSegment> segments, PdfLineJoin join, PdfLogicalLinkAnnotation? link) {
        if (join == PdfLineJoin.Space) {
            Add(segments, new PdfLogicalInlineSegment(" ", null, link));
        } else if (join == PdfLineJoin.Word && segments.Count > 0) {
            PdfLogicalInlineSegment last = segments[segments.Count - 1];
            segments.RemoveAt(segments.Count - 1);
            if (last.Text.Length > 1) segments.Add(new PdfLogicalInlineSegment(last.Text.Substring(0, last.Text.Length - 1), last.Run, last.Link, last.Quad));
        }
    }

    /// <summary>Finds, for each character of the line, the link annotation drawn over it.</summary>
    private static PdfLogicalLinkAnnotation?[] MapLinks(PdfLogicalTextBlock line, IReadOnlyList<PdfLogicalLinkAnnotation> links,
        bool exactLinkBoundaries, int firstCharacter, int emittedEnd,
        Action<PdfLogicalLinkAnnotation, PdfSelectionQuad>? onQuadMapped, out PdfSelectionQuad?[]? ownerQuads) {
        string text = line.Text;
        var owners = new PdfLogicalLinkAnnotation?[text.Length];
        ownerQuads = null;
        var candidates = new List<PdfLogicalLinkAnnotation>();
        foreach (PdfLogicalLinkAnnotation link in links) {
            if (exactLinkBoundaries && link.SourceLink.QuadRegions is { } quads) {
                if (quads.Count > 0) candidates.Add(link);
            } else if (exactLinkBoundaries || Overlaps(link, line) || OverlapsTurnedText(link, line)) {
                candidates.Add(link);
            }
        }
        if (candidates.Count == 0) return owners;

        double horizontalPadding = exactLinkBoundaries ? 0D : 1D;
        int cursor = 0;
        bool unmeasured = line.Spans.Count == 0;
        foreach (PdfTextSpan span in line.Spans) {
            if (string.IsNullOrEmpty(span.Text)) continue;
            if (!PdfLogicalTextBlock.TryFindNormalizedSpan(text, span.Text, cursor, out int start, out int end)) {
                unmeasured = true;
                continue;
            }
            cursor = end;
            int count = end - start;
            if (count <= 0) continue;
            double turn = span.RotationDegrees * Math.PI / 180D;
            bool turned = Math.Abs(span.RotationDegrees) > 0.5D;
            if (turned && exactLinkBoundaries) {
                unmeasured = true;
                continue;
            }
            string spanText = span.Text;
            bool measured = PdfTextAdvanceProjection.TryGetResolvedBoundaries(span, out double[] boundaries) &&
                boundaries.Length == spanText.Length + 1;
            if (exactLinkBoundaries && !measured) {
                boundaries = span.LeadingTrimmedCharacterBoundaries ?? Array.Empty<double>();
                measured = boundaries.Length == spanText.Length + 1;
            }
            // Turned text whose characters are all away from a link doesn't belong to it.
            if (turned && !measured) unmeasured = true;
            double[]? paintedCenters = exactLinkBoundaries ? span.SpacedPaintedGlyphCenters?.Values : null;
            if (exactLinkBoundaries && paintedCenters is null) {
                bool singleCharacter = spanText.Length == 1 || spanText.Length == 2 && char.IsSurrogatePair(spanText, 0);
                if (!span.CanLocateGlyphsByAggregateAdvance || !measured && (!singleCharacter || !(span.Advance > 0D))) continue;
            }

            // Approximate the vertical center of horizontal glyphs from their baseline and font size.
            double middle = span.FontSize * GlyphCenter;
            int source = 0;
            for (int index = start; index < end; index++) {
                if (char.IsWhiteSpace(text[index])) continue;
                // Non-space characters of the line and the span correspond one to one (TryFindNormalizedSpan).
                while (source < spanText.Length && char.IsWhiteSpace(spanText[source])) source++;
                int width = exactLinkBoundaries && index + 1 < end && char.IsSurrogatePair(text, index) ? 2 : 1;
                // A single character can use its whole span's advance. Only word-level placement estimates
                // interior positions when a span has no resolved character boundaries.
                double offsetFromOrigin = paintedCenters != null && source < paintedCenters.Length
                    ? paintedCenters[source]
                    : measured && source + width <= spanText.Length
                        ? (boundaries[source] + boundaries[source + width]) / 2D
                        : exactLinkBoundaries ? span.Advance / 2D : span.Advance * ((index - start) + width / 2D) / count;
                double center = turned ? span.X + offsetFromOrigin * Math.Cos(turn) - middle * Math.Sin(turn) : span.X + offsetFromOrigin;
                double centerY = turned ? span.Y + offsetFromOrigin * Math.Sin(turn) + middle * Math.Cos(turn) : span.Y + middle;
                source += width;
                foreach (PdfLogicalLinkAnnotation link in candidates) {
                    if (exactLinkBoundaries && link.SourceLink.QuadRegions is { } quads) {
                        PdfSelectionQuad? quad = FindCoveringQuad(link, quads, center, centerY,
                            index >= firstCharacter && index < emittedEnd ? onQuadMapped : null);
                        if (quad is null) continue;
                        ownerQuads ??= new PdfSelectionQuad?[text.Length];
                        for (int offset = 0; offset < width; offset++) ownerQuads[index + offset] = quad;
                    } else if (!(center >= link.X1 - horizontalPadding && center <= link.X2 + horizontalPadding) ||
                        (exactLinkBoundaries || turned) && !(centerY >= link.Y1 && centerY <= link.Y2)) {
                        continue;
                    }
                    for (int offset = 0; offset < width; offset++) owners[index + offset] = link;
                    break;
                }
                index += width - 1;
            }
        }

        if (exactLinkBoundaries) {
            AssignLinkSpaces(text, owners, ownerQuads);
            return owners;
        }

        // Rotated or unmapped text cannot be split by position. A link over such a line keeps the whole line, as
        // before splitting, rather than being written again on its own.
        if (unmeasured && Array.TrueForAll(owners, static owner => owner is null)) {
            int first = 0;
            int last = text.Length - 1;
            while (first <= last && char.IsWhiteSpace(text[first])) first++;
            while (last >= first && char.IsWhiteSpace(text[last])) last--;
            for (int index = first; index <= last; index++) owners[index] = candidates[0];
            return owners;
        }

        // Link rectangles are drawn by hand and can end inside a word; a word belongs to the link covering most of
        // it. Punctuation at its edges ("archive." or "(page)") keeps its own measured position. A word that two
        // links share ("Alpha/Beta" with a link over each part) is decided part by part.
        var measuredOwners = (PdfLogicalLinkAnnotation?[])owners.Clone();
        for (int wordStart = 0; wordStart < text.Length;) {
            if (!char.IsLetterOrDigit(text[wordStart])) {
                wordStart++;
                continue;
            }
            int wordEnd = wordStart;
            while (wordEnd < text.Length && !char.IsWhiteSpace(text[wordEnd])) wordEnd++;
            while (wordEnd > wordStart + 1 && !char.IsLetterOrDigit(text[wordEnd - 1])) wordEnd--;
            if (HasSeveralLinks(measuredOwners, wordStart, wordEnd)) {
                for (int partStart = wordStart; partStart < wordEnd;) {
                    if (!char.IsLetterOrDigit(text[partStart])) {
                        partStart++;
                        continue;
                    }
                    int partEnd = partStart;
                    while (partEnd < wordEnd && char.IsLetterOrDigit(text[partEnd])) partEnd++;
                    // Two links inside one run of letters ("Open" and "AI" of "OpenAI") keep their drawn boundaries.
                    if (!HasSeveralLinks(measuredOwners, partStart, partEnd)) AssignMostCommonOwner(owners, measuredOwners, partStart, partEnd);
                    partStart = partEnd;
                }
            } else {
                AssignMostCommonOwner(owners, measuredOwners, wordStart, wordEnd);
            }
            wordStart = wordEnd;
        }

        // A link that covers only part of a word ("AI" in "OpenAI") would lose all its text to the word around it
        // and then be written again on its own; it keeps the characters drawn under it instead.
        foreach (PdfLogicalLinkAnnotation link in candidates) {
            if (Array.IndexOf(owners, link) >= 0 || Array.IndexOf(measuredOwners, link) < 0) continue;
            for (int index = 0; index < text.Length; index++) {
                if (owners[index] is null && ReferenceEquals(measuredOwners[index], link)) owners[index] = link;
            }
        }

        AssignLinkSpaces(text, owners);
        return owners;
    }

    private static PdfSelectionQuad? FindCoveringQuad(PdfLogicalLinkAnnotation link, IReadOnlyList<PdfSelectionQuad> quads,
        double x, double y, Action<PdfLogicalLinkAnnotation, PdfSelectionQuad>? onQuadMapped) {
        if (double.IsNaN(x) || double.IsNaN(y)) return null;
        // Keep the first region for spacing and report every region covered by this glyph's link.
        PdfSelectionQuad? first = null;
        foreach (PdfSelectionQuad quad in quads) {
            if (!quad.Contains(x, y)) continue;
            if (onQuadMapped is null) return quad;
            first ??= quad;
            onQuadMapped(link, quad);
        }
        return first;
    }

    // Spaces within the same link region belong to it.
    private static void AssignLinkSpaces(string text, PdfLogicalLinkAnnotation?[] owners, PdfSelectionQuad?[]? ownerQuads = null) {
        int previousOwned = -1;
        for (int index = 0; index < text.Length; index++) {
            if (char.IsWhiteSpace(text[index])) continue;
            if (previousOwned >= 0 && owners[index] != null && ReferenceEquals(owners[index], owners[previousOwned]) &&
                ReferenceEquals(ownerQuads?[index], ownerQuads?[previousOwned])) {
                for (int gap = previousOwned + 1; gap < index; gap++) {
                    owners[gap] = owners[index];
                    if (ownerQuads != null) ownerQuads[gap] = ownerQuads[index];
                }
            }
            previousOwned = index;
        }

    }

    /// <summary>Finds where the character at <paramref name="index"/> of the line text begins on the page.</summary>
    internal static bool TryGetCharacterStart(PdfLogicalTextBlock line, int index, out double x) {
        x = 0D;
        string text = line.Text;
        int cursor = 0;
        foreach (PdfTextSpan span in line.Spans) {
            if (string.IsNullOrEmpty(span.Text)) continue;
            if (!PdfLogicalTextBlock.TryFindNormalizedSpan(text, span.Text, cursor, out int start, out int end)) continue;
            cursor = end;
            if (index < start || index >= end) continue;
            if (Math.Abs(span.RotationDegrees) > 0.5D) return false;
            string spanText = span.Text;
            if (PdfTextAdvanceProjection.TryGetResolvedBoundaries(span, out double[] boundaries) &&
                boundaries.Length == spanText.Length + 1) {
                // Non-space characters of the line and the span correspond one to one (TryFindNormalizedSpan).
                int preceding = 0;
                for (int position = start; position < index; position++) {
                    if (!char.IsWhiteSpace(text[position])) preceding++;
                }
                int source = 0;
                while (source < spanText.Length && (char.IsWhiteSpace(spanText[source]) || preceding-- > 0)) source++;
                x = span.X + boundaries[source];
            } else {
                x = span.X + span.Advance * (index - start) / Math.Max(1, end - start);
            }
            return true;
        }
        return false;
    }

    private static void AssignMostCommonOwner(PdfLogicalLinkAnnotation?[] owners, PdfLogicalLinkAnnotation?[] measured, int start, int end) {
        PdfLogicalLinkAnnotation? owner = MostCommonOwner(measured, start, end);
        for (int index = start; index < end; index++) owners[index] = owner;
    }

    private static bool HasSeveralLinks(PdfLogicalLinkAnnotation?[] owners, int start, int end) {
        PdfLogicalLinkAnnotation? first = null;
        for (int index = start; index < end; index++) {
            PdfLogicalLinkAnnotation? owner = owners[index];
            if (owner is null) continue;
            if (first is null) first = owner;
            else if (!ReferenceEquals(first, owner)) return true;
        }
        return false;
    }

    /// <summary>The link drawn over most characters of a word; null when most of it is outside every link.</summary>
    private static PdfLogicalLinkAnnotation? MostCommonOwner(PdfLogicalLinkAnnotation?[] owners, int start, int end) {
        // One pass; a line has only the few links that overlap it, so the tally stays short.
        var links = new List<PdfLogicalLinkAnnotation>(2);
        var counts = new List<int>(2);
        int unowned = 0;
        for (int index = start; index < end; index++) {
            PdfLogicalLinkAnnotation? owner = owners[index];
            if (owner is null) {
                unowned++;
                continue;
            }
            int slot = 0;
            while (slot < links.Count && !ReferenceEquals(links[slot], owner)) slot++;
            if (slot == links.Count) {
                links.Add(owner);
                counts.Add(0);
            }
            counts[slot]++;
        }

        PdfLogicalLinkAnnotation? best = null;
        int bestCount = 0;
        for (int slot = 0; slot < links.Count; slot++) {
            if (counts[slot] > bestCount) {
                best = links[slot];
                bestCount = counts[slot];
            }
        }
        return bestCount > unowned ? best : null;
    }

    private static PdfLogicalLinkAnnotation? FirstOwner(PdfLogicalLinkAnnotation?[] owners) {
        foreach (PdfLogicalLinkAnnotation? owner in owners) {
            if (owner != null) return owner;
        }
        return null;
    }

    private static void Add(List<PdfLogicalInlineSegment> segments, PdfLogicalInlineSegment segment, Func<PdfLogicalTextRun, PdfLogicalTextRun, bool>? keepsApart = null) {
        if (segment.Text.Length == 0) return;
        if (segments.Count > 0) {
            PdfLogicalInlineSegment previous = segments[segments.Count - 1];
            if (ReferenceEquals(previous.Link, segment.Link) && ReferenceEquals(previous.Quad, segment.Quad)
                && ((segment.Run is null && IsBlank(segment.Text)) || SameStyle(previous.Run, segment.Run) && !(previous.Run is { } left && segment.Run is { } right && keepsApart?.Invoke(left, right) == true))) {
                segments[segments.Count - 1] = new PdfLogicalInlineSegment(previous.Text + segment.Text,
                    previous.Run ?? segment.Run, previous.Link, previous.Quad);
                return;
            }
        }
        segments.Add(segment);
    }

    private static bool IsBlank(string text) {
        foreach (char ch in text) {
            if (!char.IsWhiteSpace(ch)) return false;
        }
        return true;
    }

    /// <summary>True when two runs would be written with the same character formatting.</summary>
    internal static bool SameStyle(PdfLogicalTextRun? left, PdfLogicalTextRun? right) {
        if (ReferenceEquals(left, right)) return true;
        if (left is null || right is null) return false;
        return left.Bold == right.Bold &&
            left.Italic == right.Italic &&
            Math.Abs(left.FontSize - right.FontSize) < 0.1D &&
            string.Equals(left.BaseFont, right.BaseFont, StringComparison.Ordinal) &&
            Nullable.Equals(left.Color, right.Color);
    }
}
