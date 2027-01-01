using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;
using PptCore = OfficeIMO.PowerPoint;

namespace OfficeIMO.Pdf.PowerPoint;

public static partial class PdfPowerPointConverterExtensions {
    private enum TextGroupKind { Paragraph, Title, List }

    /// <summary>Source lines that belong together in one text box: a wrapped paragraph, the slide title or a list.</summary>
    private sealed class TextGroup {
        internal TextGroup(TextGroupKind kind) => Kind = kind;
        internal TextGroupKind Kind { get; }
        internal List<TextGroupParagraph> Paragraphs { get; } = new();
        internal IEnumerable<PdfCore.PdfLogicalTextBlock> Lines => Paragraphs.SelectMany(static paragraph => paragraph.Lines);
    }

    private sealed record TextGroupParagraph(
        IReadOnlyList<PdfCore.PdfLogicalTextBlock> Lines,
        PdfCore.PdfLogicalListItem? Item,
        OfficeAlignment Alignment,
        double Indent) {
        /// <summary>The printed marker, when the source sets it as a line of its own beside the text.</summary>
        internal PdfCore.PdfLogicalTextBlock? Marker { get; init; }
        internal double Left => Marker?.XStart ?? Lines[0].XStart;
    }

    private static TextGroupParagraph CreateListParagraph(PdfCore.PdfLogicalListItem item, IReadOnlyList<PdfCore.PdfLogicalTextBlock> lines, PdfCore.PdfLogicalTextBlock? marker) =>
        new(lines, item, OfficeAlignment.Left, 0D) { Marker = marker };

    /// <summary>Joins paragraphs that the reader ended after a full line in the middle of a sentence.</summary>
    private static List<IReadOnlyList<PdfCore.PdfLogicalTextBlock>> JoinContinuedParagraphs(PdfCore.PdfLogicalPage page) {
        var joined = new List<IReadOnlyList<PdfCore.PdfLogicalTextBlock>>();
        double pitch = 0D;
        foreach (PdfCore.PdfLogicalParagraph paragraph in page.Paragraphs) {
            if (paragraph.Lines.Count == 0) continue;
            PdfCore.PdfLogicalTextBlock after = paragraph.Lines[0];
            if (joined.Count > 0 && joined[joined.Count - 1] is var lines && lines[lines.Count - 1] is var before && Continues(before, after, paragraph.Lines)) {
                if (before.NextLine == PdfCore.PdfLineJoin.Space && page.Analysis.LineBreakWords is { } words) before.NextLine = words.GetJoin(before.Text, after.Text);
                joined[joined.Count - 1] = lines.Concat(paragraph.Lines).ToArray();
            } else joined.Add(paragraph.Lines);
            IReadOnlyList<PdfCore.PdfLogicalTextBlock> last = joined[joined.Count - 1];
            pitch = last.Count > 1 ? last[last.Count - 2].BaselineY - last[last.Count - 1].BaselineY : 0D;
        }
        return joined;

        bool Continues(PdfCore.PdfLogicalTextBlock before, PdfCore.PdfLogicalTextBlock after, IReadOnlyList<PdfCore.PdfLogicalTextBlock> next) {
            double size = before.FontSize, step = before.BaselineY - after.BaselineY, right = next.Max(static line => line.XEnd);
            string text = before.Text.TrimEnd();
            return size > 0D && Math.Abs(after.FontSize - size) <= 0.5D && step > size * 0.5D && step <= size * 1.45D &&
                (pitch <= 0D || Math.Abs(step - pitch) <= size * 0.15D) && Math.Abs(before.XStart - after.XStart) <= size * 0.2D &&
                before.XEnd >= right - size * 2D && text.Length > 0 && text[text.Length - 1] is not ('.' or '!' or '?' or ':') &&
                page.SplitAtWideGaps(before, 1D).Count == 1 && page.SplitAtWideGaps(after, 1D).Count == 1 && (next.Count == 1 || next[0].BaselineY - next[1].BaselineY > size * 0.5D);
        }
    }

    /// <summary>Finds a marker that the page sets as a line of its own, at the left of the first line of text.</summary>
    private static PdfCore.PdfLogicalTextBlock? FindSeparateMarker(PdfCore.PdfLogicalListItem item) {
        foreach (PdfCore.PdfLogicalTextBlock line in item.Lines) {
            if (!string.Equals(line.Text.Trim(), item.Marker, StringComparison.Ordinal)) continue;
            PdfCore.PdfLogicalTextBlock? first = item.Lines.FirstOrDefault(other => !ReferenceEquals(other, line));
            if (first != null && first.XStart >= line.XEnd && Math.Abs(first.BaselineY - line.BaselineY) < first.FontSize * 0.5D) return line;
        }
        return null;
    }

    /// <summary>
    /// Splits lines where the next one can't follow in the same text box: it starts higher, as in the next column, or
    /// much lower, as a footnote does, or beside the text.
    /// </summary>
    private static List<List<PdfCore.PdfLogicalTextBlock>> SplitAtJumps(IEnumerable<PdfCore.PdfLogicalTextBlock> lines) {
        var pieces = new List<List<PdfCore.PdfLogicalTextBlock>>();
        PdfCore.PdfLogicalTextBlock? previous = null;
        foreach (PdfCore.PdfLogicalTextBlock line in lines) {
            double size = previous == null ? 0D : Math.Max(previous.FontSize, line.FontSize), step = previous == null ? 0D : previous.BaselineY - line.BaselineY;
            bool follows = previous != null && step > size * 0.5D && step <= size * 2.5D && line.XStart < previous.XEnd && line.XEnd > previous.XStart;
            if (!follows) pieces.Add(new List<PdfCore.PdfLogicalTextBlock>());
            pieces[pieces.Count - 1].Add(line);
            previous = line;
        }
        return pieces;
    }

    /// <summary>A line of the page under or through text, from <see cref="Left"/> to <see cref="Right"/>. The colour is null where it is the one of the text. A kept line stays an object of its own.</summary>
    private sealed record DrawnLine(double Left, double Right, bool Through, OfficeColor? Color, bool Kept = false) {
        /// <summary>Whether the middle of a character is above the line.</summary>
        internal static bool Covers(double left, double right, double characterLeft, double characterRight) =>
            (characterLeft + characterRight) / 2D is var middle && middle > left && middle < right;
    }

    /// <summary>
    /// Links carried onto slide text, and the lines that the page draws under or through it. Links to other pages wait
    /// until every slide exists.
    /// </summary>
    private sealed class SlideLinks {
        private static readonly HashSet<string> AllowedSchemes = new(StringComparer.OrdinalIgnoreCase) {
            Uri.UriSchemeHttp, Uri.UriSchemeHttps, Uri.UriSchemeMailto
        };
        private readonly List<(PptCore.PowerPointTextRun Run, int Page, PdfCore.PdfLogicalLinkAnnotation Link, int Slide)> _pending = new();
        // A page selected twice puts the same annotations on two slides, and each slide counts its own.
        private readonly HashSet<(int Slide, PdfCore.PdfLogicalLinkAnnotation Link)> _carried = new();
        private int _slide;

        internal int CarriedCount => _carried.Count;

        /// <summary>The lines under and through the text of each span.</summary>
        private readonly Dictionary<PdfCore.PdfTextSpan, List<DrawnLine>> _drawnLines = new();
        private readonly Dictionary<PdfCore.PdfLogicalTextRun, (bool Under, bool Through, OfficeColor? Color, DrawnLine? Kept)> _decorated = new();

        /// <summary>Whether the slides become ODP, where PowerPoint draws its underline below every link.</summary>
        internal bool ForOpenDocument { get; set; }

        /// <summary>Whether the text of tables is written. A line inside a table is no object of its own there.</summary>
        internal bool WritesTables { get; set; }

        /// <summary>Whether the lines of the page are known, so that a link without one hides the underline of PowerPoint.</summary>
        internal bool HidesUnderlines { get; private set; }

        /// <summary>Whether text is only written to measure it, so that no link counts.</summary>
        internal bool Measures { get; set; }

        internal void AddDrawnLine(IEnumerable<PdfCore.PdfTextSpan> spans, DrawnLine line) {
            foreach (PdfCore.PdfTextSpan span in spans) {
                if (!_drawnLines.TryGetValue(span, out List<DrawnLine>? lines)) _drawnLines.Add(span, lines = new List<DrawnLine>());
                lines.Add(line);
            }
        }

        /// <summary>The runs of a line of text, which also begin and end where a line under or through some words does.</summary>
        internal IReadOnlyList<PdfCore.PdfLogicalTextRun> GetRuns(PdfCore.PdfLogicalTextBlock text) => GetRuns(text, text.Runs);

        internal IReadOnlyList<PdfCore.PdfLogicalTextRun> GetRuns(PdfCore.PdfLogicalTextBlock text, IReadOnlyList<PdfCore.PdfLogicalTextRun> source) {
            DrawnLine[] lines = text.Spans.SelectMany(span => _drawnLines.TryGetValue(span, out List<DrawnLine>? drawn) ? drawn : Enumerable.Empty<DrawnLine>()).Distinct().ToArray();
            if (lines.Length == 0 || source.Count == 0) return source;
            (PdfCore.PdfTextSpan? Span, double Left, double Right)[] characters = PdfCore.PdfLogicalInlineText.MeasureCharacters(text);
            var states = new (bool Under, bool Through, OfficeColor? Color, DrawnLine? Kept)[characters.Length];
            int previous = -1;
            for (int index = 0; index < characters.Length; index++) {
                if (characters[index].Span is not { } span) continue;
                if (_drawnLines.TryGetValue(span, out List<DrawnLine>? drawn)) {
                    foreach (DrawnLine line in drawn) {
                        if (!DrawnLine.Covers(line.Left, line.Right, characters[index].Left, characters[index].Right)) continue;
                        states[index] = line.Kept ? (states[index].Under, states[index].Through, states[index].Color, line)
                            : (states[index].Under || !line.Through, states[index].Through || line.Through, line.Color ?? states[index].Color, states[index].Kept);
                    }
                }
                // The spaces between two words belong to the line that both of them have.
                if (previous >= 0 && states[previous] == states[index]) {
                    for (int gap = previous + 1; gap < index; gap++) states[gap] = states[index];
                }
                previous = index;
            }
            var runs = new List<PdfCore.PdfLogicalTextRun>();
            int position = 0;
            foreach (PdfCore.PdfLogicalTextRun run in source) {
                int end = Math.Min(position + run.Text.Length, states.Length);
                for (int start = position; start < end;) {
                    int next = start + 1;
                    while (next < end && states[next] == states[start]) next++;
                    var part = new PdfCore.PdfLogicalTextRun(text.Text.Substring(start, next - start), run.SourceSpan);
                    if (states[start] != default) _decorated[part] = states[start];
                    runs.Add(part);
                    start = next;
                }
                position = end;
            }
            return runs;
        }

        /// <summary>Whether a line that stays an object of its own marks some of the text.</summary>
        internal bool IsMarked(PdfCore.PdfLogicalTextBlock text) =>
            text.Spans.Any(span => _drawnLines.TryGetValue(span, out List<DrawnLine>? drawn) && drawn.Any(static line => line.Kept));

        internal bool IsDecorated(PdfCore.PdfLogicalTextRun? run) => run != null && FindDrawnLine(run) is ({ Under: true } or { Through: true });

        /// <summary>Whether two runs need lines of their own. A line that stays an object changes the text only in ODP and in tables.</summary>
        internal bool DrawnLinesDiffer(PdfCore.PdfLogicalTextRun left, PdfCore.PdfLogicalTextRun right) =>
            ForOpenDocument || WritesTables ? FindDrawnLine(left) != FindDrawnLine(right)
                : FindDrawnLine(left) with { Kept = null } != FindDrawnLine(right) with { Kept = null };

        private (bool Under, bool Through, OfficeColor? Color, DrawnLine? Kept) FindDrawnLine(PdfCore.PdfLogicalTextRun run) =>
            _decorated.TryGetValue(run, out (bool Under, bool Through, OfficeColor? Color, DrawnLine? Kept) drawn) ? drawn : default;

        internal void ApplyDrawnLine(PptCore.PowerPointTextRun run, PdfCore.PdfLogicalTextRun source, PdfCore.PdfLogicalLinkAnnotation? link = null) {
            (bool under, bool through, OfficeColor? color, DrawnLine? kept) = FindDrawnLine(source);
            if (through) run.Strikethrough = true;
            if (under) {
                // PowerPoint underlines a link itself, in the colour of its text.
                if (link == null || color != null) run.Underline = true;
                if (color != null) run.SetUnderlineFill(color);
            } else if (link != null && HidesUnderlines) {
                if (kept != null && WritesTables) return;
                // The underline that PowerPoint adds to a link in ODP is part of the line below it when both have one colour.
                if (ForOpenDocument && kept is { Through: false, Color: { A: byte.MaxValue } marked }) {
                    run.Underline = true;
                    run.SetUnderlineFill(marked);
                } else run.SetUnderlineFill(null);
            }
        }

        internal void StartSlide(bool hidesUnderlines) {
            _slide++;
            HidesUnderlines = hidesUnderlines;
            WritesTables = false;
        }

        /// <summary>Whether the text gets the link, now or once every slide exists.</summary>
        internal bool Apply(PptCore.PowerPointTextRun run, PdfCore.PdfLogicalLinkAnnotation link) {
            if (Measures) return false;
            if (!string.IsNullOrWhiteSpace(link.Uri)) {
                if (!Uri.TryCreate(link.Uri, UriKind.Absolute, out Uri? uri) || !AllowedSchemes.Contains(uri.Scheme)) return false;
                run.Hyperlink = uri;
                _carried.Add((_slide, link));
                return true;
            } else if (link.IsInternalDestinationLink && link.DestinationPageNumber is int page) {
                _pending.Add((run, page, link, _slide));
                return true;
            }
            return false;
        }

        internal void ResolvePages(PptCore.PowerPointDocument presentation, IReadOnlyList<PdfPowerPointEditablePageEntry> pages) {
            foreach ((PptCore.PowerPointTextRun run, int page, PdfCore.PdfLogicalLinkAnnotation link, int slide) in _pending) {
                PdfPowerPointEditablePageEntry? target = pages.FirstOrDefault(entry => entry.PageNumber == page);
                if (target == null) continue;
                run.SetHyperlink(presentation.Slides[target.SlideIndex]);
                _carried.Add((slide, link));
            }
        }
    }

    private static Dictionary<PdfCore.PdfLogicalTextBlock, TextGroup> BuildTextGroups(
        PdfCore.PdfLogicalPage page,
        TableLines tables,
        HashSet<PdfCore.PdfLogicalTextBlock> rows,
        ColumnRules rules,
        Dictionary<PdfCore.PdfLogicalTextBlock, PdfCore.PdfLogicalTextBlock> roots,
        CancellationToken cancellationToken) {
        var byLine = new Dictionary<PdfCore.PdfLogicalTextBlock, TextGroup>();
        if (page.RotationDegrees != 0 || page.TextBlocks.Count == 0) return byLine;
        var blockBySpan = new Dictionary<PdfCore.PdfTextSpan, PdfCore.PdfLogicalTextBlock>();
        var apart = new HashSet<PdfCore.PdfLogicalTextBlock>();
        foreach (PdfCore.PdfLogicalTextBlock block in page.TextBlocks) {
            foreach (PdfCore.PdfTextSpan span in block.Spans) {
                // Words that a run sets apart with spaces stay where they are.
                if (blockBySpan.TryGetValue(span, out PdfCore.PdfLogicalTextBlock? other)) apart.UnionWith(new[] { block, other });
                blockBySpan[span] = block;
            }
        }

        TextGroup? openList = null, column = null;
        var remainders = new List<IReadOnlyList<PdfCore.PdfLogicalTextBlock>>();
        foreach (PdfCore.PdfLogicalListItem item in page.ListItems) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!item.CanProjectAsList || item.IsContentsEntry || item.Marker.Length == 0 || item.IsOrdered && !TryGetNumberingScheme(item, out _)) {
                openList = null;
                continue;
            }
            PdfCore.PdfLogicalTextBlock? marker = FindSeparateMarker(item);
            List<List<PdfCore.PdfLogicalTextBlock>> pieces = SplitAtJumps(item.Lines.Where(line => !ReferenceEquals(line, marker)));
            IReadOnlyList<PdfCore.PdfLogicalTextBlock> claimed = pieces.Count == 0 ? item.Lines : marker == null ? pieces[0] : pieces[0].Prepend(marker).ToArray();
            if (pieces.Count == 0 || !TryClaim(claimed, out List<PdfCore.PdfLogicalTextBlock> blocks)) {
                openList = null;
                continue;
            }
            remainders.AddRange(pieces.Skip(1));
            TextGroupParagraph paragraph = CreateListParagraph(item, pieces[0], marker);
            if (openList == null || !ContinuesList(openList, paragraph, page)) openList = new TextGroup(TextGroupKind.List);
            openList.Paragraphs.Add(paragraph);
            foreach (PdfCore.PdfLogicalTextBlock block in blocks) byLine[block] = openList;
        }

        if (FindSlideTitle(page) is { } heading && TryClaim(heading.Lines, out List<PdfCore.PdfLogicalTextBlock> titleBlocks)) {
            OfficeAlignment alignment = OfficeAlignment.Left;
            double indent = 0D;
            if (heading.Lines.Count == 1 || TryDescribeWrappedLines(page, heading.Lines, out alignment, out indent)) {
                Add(TextGroupKind.Title, heading.Lines, titleBlocks, alignment, indent);
            }
        }
        foreach (IReadOnlyList<PdfCore.PdfLogicalTextBlock> lines in JoinContinuedParagraphs(page)
                     .Concat(page.Headings.Select(static candidate => candidate.Lines)).Concat(remainders).SelectMany(SplitAtJumps).SelectMany(SplitAtFormulas)) {
            cancellationToken.ThrowIfCancellationRequested();
            // Rows of a small table that the reader took for text; justified text has such gaps in single lines only.
            if (lines.Count == 1 ? page.SplitAtWideGaps(lines[0], 1D).Count > 2 : lines.Count >= 3 && lines.Count(line => page.SplitAtWideGaps(line, 1D).Count > 1) * 2 > lines.Count) {
                rows.UnionWith(lines);
                continue;
            }
            if (lines.Count < 2 || lines.Any(line => page.SplitAtWideGaps(line, WideGapInEms).Count > 1 || IsRowOfFigures(page, line)) || !TryClaim(lines, out List<PdfCore.PdfLogicalTextBlock> blocks) ||
                !TryDescribeWrappedLines(page, lines, out OfficeAlignment alignment, out double indent)) continue;
            Add(TextGroupKind.Paragraph, lines, blocks, alignment, indent);
        }
        return byLine;

        // A line around a fraction or a root stands on its own, and the text above and below it stays together.
        IEnumerable<List<PdfCore.PdfLogicalTextBlock>> SplitAtFormulas(List<PdfCore.PdfLogicalTextBlock> lines) {
            var piece = new List<PdfCore.PdfLogicalTextBlock>();
            foreach (PdfCore.PdfLogicalTextBlock line in lines) {
                if (!SurroundsOtherText(page, roots, line)) {
                    piece.Add(line);
                    continue;
                }
                if (piece.Count > 0) yield return piece;
                yield return new List<PdfCore.PdfLogicalTextBlock> { line };
                piece = new List<PdfCore.PdfLogicalTextBlock>();
            }
            if (piece.Count > 0) yield return piece;
        }

        void Add(TextGroupKind kind, IReadOnlyList<PdfCore.PdfLogicalTextBlock> lines, List<PdfCore.PdfLogicalTextBlock> blocks, OfficeAlignment alignment, double indent) {
            var paragraph = new TextGroupParagraph(lines, null, alignment, indent);
            TextGroup group = kind == TextGroupKind.Paragraph && column != null && ContinuesColumn(column, paragraph, page) ? column : new TextGroup(kind);
            group.Paragraphs.Add(paragraph);
            if (kind == TextGroupKind.Paragraph) column = group;
            foreach (PdfCore.PdfLogicalTextBlock block in blocks) byLine[block] = group;
        }

        // Every line must be upright text that is fully recovered, outside tables, and not already in another group.
        bool TryClaim(IReadOnlyList<PdfCore.PdfLogicalTextBlock> lines, out List<PdfCore.PdfLogicalTextBlock> blocks) {
            blocks = new List<PdfCore.PdfLogicalTextBlock>();
            var spans = new HashSet<PdfCore.PdfTextSpan>(lines.SelectMany(static line => line.Spans));
            foreach (PdfCore.PdfLogicalTextBlock line in lines) {
                if (line.Spans.Count == 0 || line.IsTableContent ||
                    line.Spans.Any(static span => Math.Abs(span.RotationDegrees) > 0.01D) ||
                    !CanReconstructEditableTextBlock(line, page) || apart.Contains(line) || IsSetOutWithSpaces(line) || IsDrawnWithSigns(line) || SurroundsOtherText(page, roots, line) || rules.Split(line).Count > 1 || tables.Holds(line) || tables.Loose.Contains(line)) return false;
                foreach (PdfCore.PdfTextSpan span in line.Spans) {
                    if (!blockBySpan.TryGetValue(span, out PdfCore.PdfLogicalTextBlock? block)) {
                        if (string.IsNullOrWhiteSpace(span.Text)) continue;
                        return false;
                    }
                    if (byLine.ContainsKey(block)) return false;
                    if (!blocks.Contains(block)) blocks.Add(block);
                }
            }
            return blocks.Count > 0 && blocks.All(block => block.Spans.All(span => spans.Contains(span) || string.IsNullOrWhiteSpace(span.Text)));
        }
    }

    /// <summary>Whether a line in a font of even width keeps its words apart with more spaces than follow a sentence, as a drawing made of text does.</summary>
    private static bool IsSetOutWithSpaces(PdfCore.PdfLogicalTextBlock line) =>
        CountSpaces(line) is { } spaces && Enumerable.Range(1, spaces.Length - 1).Any(index => spaces[index] > 2 || spaces[index] == 2 && ".:;!?".IndexOf(line.Text[index - 1]) < 0);

    // The rules of a table made of text, and the like.
    private static bool IsDrawnWithSigns(PdfCore.PdfLogicalTextBlock line) =>
        line.Text.Length > 3 && line.Text.Count(static character => "+-=|_*".IndexOf(character) >= 0) * 2 > line.Text.Length;

    /// <summary>
    /// The number of spaces that the page has for each space of a line in a font of even width, which the text of the
    /// line keeps as one. Returns nothing for other lines.
    /// </summary>
    private static int[]? CountSpaces(PdfCore.PdfLogicalTextBlock line) {
        if (line.Text.Length < 3 || line.Text.IndexOf(' ') < 0) return null;
        (PdfCore.PdfTextSpan? Span, double Left, double Right)[] characters = PdfCore.PdfLogicalInlineText.MeasureCharacters(line);
        double width = 0D;
        var spaces = new int[characters.Length];
        for (int index = 0; index < characters.Length; index++) {
            (PdfCore.PdfTextSpan? span, double left, double right) = characters[index];
            if (span == null) {
                if (line.Text[index] != ' ' || index == 0 || index + 1 == characters.Length || characters[index - 1].Span == null || characters[index + 1].Span == null) return null;
                continue;
            }
            if (width == 0D) width = right - left;
            if (width <= 0D || Math.Abs(right - left - width) > width * 0.02D) return null;
        }
        for (int index = 0; index < characters.Length; index++) {
            if (characters[index].Span != null) continue;
            double count = (characters[index + 1].Left - characters[index - 1].Right) / width;
            spaces[index] = (int)Math.Round(count);
            if (spaces[index] < 1 || Math.Abs(count - spaces[index]) > 0.1D) return null;
        }
        return spaces;
    }

    private static List<PdfCore.PdfLogicalInlineSegment> RestoreSpaces(PdfCore.PdfLogicalTextBlock line, List<PdfCore.PdfLogicalInlineSegment> segments) {
        if (CountSpaces(line) is not { } spaces || !spaces.Any(static count => count > 1) || segments.Sum(static segment => segment.Text.Length) != spaces.Length) return segments;
        int position = 0;
        return segments.Select(segment => new PdfCore.PdfLogicalInlineSegment(
            string.Concat(segment.Text.Select(character => spaces[position++] is > 1 and var count ? new string(' ', count) : character.ToString())),
            segment.Run, segment.Link, segment.Quad)).ToList();
    }

    /// <summary>Whether a line leaves a gap for text that stands higher or lower, such as a fraction.</summary>
    private static bool SurroundsOtherText(PdfCore.PdfLogicalPage page, Dictionary<PdfCore.PdfLogicalTextBlock, PdfCore.PdfLogicalTextBlock> roots, PdfCore.PdfLogicalTextBlock line) =>
        line.Spans.Count > 1 && page.TextBlocks.Any(other => !ReferenceEquals(other, line) && (Math.Abs(other.BaselineY - line.BaselineY) < line.FontSize * 0.75D || roots.TryGetValue(other, out PdfCore.PdfLogicalTextBlock? content) && ReferenceEquals(content, line)) &&
            other.XStart > line.XStart + line.FontSize && other.XEnd < line.XEnd - line.FontSize) && page.SplitAtWideGaps(line, FractionGapInEms).Count > 1;

    // Figures side by side with gaps between them are cells, which text with even edges has no more than a few of.
    private static bool IsRowOfFigures(PdfCore.PdfLogicalPage page, PdfCore.PdfLogicalTextBlock line) =>
        page.SplitAtWideGaps(line, CellGapInEms) is { Count: > 1 } cells &&
        cells.Count(static cell => cell.Text.Any(char.IsDigit) && !cell.Text.Any(char.IsLetter)) is int figures && (figures == cells.Count || cells.Count > 2 && figures * 2 > cells.Count);

    // The title is the one heading set larger than all other text on the slide.
    private static PdfCore.PdfLogicalHeading? FindSlideTitle(PdfCore.PdfLogicalPage page) {
        PdfCore.PdfLogicalHeading? title = page.Headings.OrderByDescending(static heading => heading.FontSize).FirstOrDefault();
        if (title == null) return null;
        var lines = new HashSet<PdfCore.PdfTextSpan>(title.Lines.SelectMany(static line => line.Spans));
        return page.TextBlocks.All(block => block.FontSize < title.FontSize - 0.5D || block.Spans.Any(lines.Contains)) ? title : null;
    }

    private static bool ContinuesList(TextGroup list, TextGroupParagraph next, PdfCore.PdfLogicalPage page) {
        TextGroupParagraph previous = list.Paragraphs[list.Paragraphs.Count - 1];
        PdfCore.PdfLogicalTextBlock above = previous.Lines[previous.Lines.Count - 1], below = next.Lines[0];
        double gap = above.BaselineY - below.BaselineY;
        double size = Math.Max(above.FontSize, below.FontSize);
        if (gap <= 0D || gap > size * 3D || previous.Item!.IsOrdered != next.Item!.IsOrdered && previous.Item.Level == next.Item.Level ||
            below.XStart > above.XEnd || Math.Abs(below.XStart - previous.Left) > size * 4D) return false;
        return !page.TextBlocks.Any(block => block.BaselineY < above.BaselineY - 0.5D && block.BaselineY > below.BaselineY + 0.5D &&
            !ReferenceEquals(block, previous.Marker) && !ReferenceEquals(block, next.Marker) && block.XStart < Math.Max(above.XEnd, below.XEnd) && block.XEnd > Math.Min(above.XStart, below.XStart));
    }

    /// <summary>
    /// Whether a paragraph goes on below the last one of a text box, so that both share it. Text that needs another line
    /// than in the source then moves the rest down instead of running over it.
    /// </summary>
    private static bool ContinuesColumn(TextGroup column, TextGroupParagraph next, PdfCore.PdfLogicalPage page) {
        TextGroupParagraph previous = column.Paragraphs[column.Paragraphs.Count - 1];
        PdfCore.PdfLogicalTextBlock above = previous.Lines[previous.Lines.Count - 1], below = next.Lines[0];
        double size = above.FontSize, tolerance = Math.Max(1.5D, size * 0.08D), pitch = next.Lines[0].BaselineY - next.Lines[1].BaselineY, gap = above.BaselineY - below.BaselineY;
        if (previous.Alignment is not (OfficeAlignment.Left or OfficeAlignment.Justify) || next.Alignment is not (OfficeAlignment.Left or OfficeAlignment.Justify) ||
            Math.Abs(below.FontSize - size) > size * 0.05D || gap < pitch * 0.9D || gap > pitch * 2.2D ||
            Math.Abs(previous.Lines[1].XStart - next.Lines[1].XStart) > tolerance || Math.Abs(GetLeft(previous) - GetLeft(next)) > tolerance ||
            Math.Abs(GetRight(previous) - GetRight(next)) > size * 3D) return false;
        return !page.TextBlocks.Any(block => block.BaselineY < above.BaselineY - 0.5D && block.BaselineY > below.BaselineY + 0.5D &&
            block.XStart < Math.Max(above.XEnd, below.XEnd) && block.XEnd > Math.Min(above.XStart, below.XStart));

        static double GetLeft(TextGroupParagraph paragraph) => paragraph.Lines.Min(static line => line.XStart);
        static double GetRight(TextGroupParagraph paragraph) => paragraph.Lines.Max(static line => line.XEnd);
    }

    /// <summary>Recognizes lines that one text box can hold: an even pitch and size, and a shared edge or centre.</summary>
    private static bool TryDescribeWrappedLines(PdfCore.PdfLogicalPage page, IReadOnlyList<PdfCore.PdfLogicalTextBlock> lines, out OfficeAlignment alignment, out double indent) {
        alignment = OfficeAlignment.Left;
        indent = 0D;
        double size = lines[0].FontSize, pitch = lines[0].BaselineY - lines[1].BaselineY;
        if (size <= 0D || pitch < size * 0.7D || pitch > size * 2.2D) return false;
        // Single words below each other are a column of values. Text written without spaces joins its lines without one.
        if (lines.Count > 2 && lines.All(static line => !line.Text.Trim().Contains(' ')) && lines.Take(lines.Count - 1).All(static line => line.NextLine == PdfCore.PdfLineJoin.Space)) return false;
        for (int index = 1; index < lines.Count; index++) {
            if (Math.Abs(lines[index].FontSize - size) > size * 0.1D ||
                Math.Abs(lines[index - 1].BaselineY - lines[index].BaselineY - pitch) > size * 0.15D) return false;
        }
        double tolerance = Math.Max(1.5D, size * 0.08D);
        double left = lines[1].XStart, right = lines.Max(static line => line.XEnd);
        bool bodyLeft = lines.Skip(1).All(line => Math.Abs(line.XStart - left) <= tolerance);
        double firstOffset = lines[0].XStart - left;
        double centre = (lines[0].XStart + lines[0].XEnd) / 2D;
        // Both edges are even in every line but the last one.
        bool justified = lines.Count > 2 && bodyLeft && lines.Take(lines.Count - 1).All(line => Math.Abs(line.XEnd - right) <= tolerance);
        if (justified && Math.Abs(firstOffset) <= size * 4D) {
            alignment = OfficeAlignment.Justify;
            indent = Math.Abs(firstOffset) <= tolerance ? 0D : firstOffset;
        } else if (bodyLeft && Math.Abs(firstOffset) <= tolerance) alignment = OfficeAlignment.Left;
        // Two lines with an even right edge: where others start at the left edge too, the first one is indented.
        else if (lines.Count == 2 && firstOffset > 0D && firstOffset <= size * 2.5D && Math.Abs(lines[0].XEnd - lines[1].XEnd) <= tolerance &&
            page.TextBlocks.Count(block => Math.Abs(block.XStart - left) <= tolerance) > 2) indent = firstOffset;
        else if (lines.All(line => Math.Abs((line.XStart + line.XEnd) / 2D - centre) <= tolerance)) alignment = OfficeAlignment.Center;
        else if (lines.All(line => Math.Abs(line.XEnd - right) <= tolerance)) alignment = OfficeAlignment.Right;
        else if (bodyLeft && Math.Abs(firstOffset) <= size * 4D) indent = firstOffset;
        else return false;

        return true;
    }

    /// <summary>
    /// Finds the lines that end although the next word would still have fitted, which means the author broke them there.
    /// The least room that a natural line end lacks is what the box can grow without pulling a word up.
    /// </summary>
    private static HashSet<PdfCore.PdfLogicalTextBlock> FindForcedBreaks(TextGroup group, double left, double right, out double slack) {
        var breaks = new HashSet<PdfCore.PdfLogicalTextBlock>();
        slack = double.PositiveInfinity;
        foreach (TextGroupParagraph paragraph in group.Paragraphs) {
            if (IsColumnOfEntries(paragraph.Lines)) {
                breaks.UnionWith(paragraph.Lines.Take(paragraph.Lines.Count - 1));
                continue;
            }
            for (int index = 1; index < paragraph.Lines.Count; index++) {
                PdfCore.PdfLogicalTextBlock previous = paragraph.Lines[index - 1], next = paragraph.Lines[index];
                // A line that ends inside a word was full, and the rest of the word needs little room.
                if (previous.NextLine != PdfCore.PdfLineJoin.Space) {
                    slack = Math.Min(slack, previous.FontSize);
                    continue;
                }
                int firstWord = next.Text.IndexOf(' ');
                double wordWidth = (next.XEnd - next.XStart) * (firstWord < 0 ? 1D : firstWord / (double)next.Text.Length);
                double free = paragraph.Alignment is OfficeAlignment.Center or OfficeAlignment.Right
                    ? right - left - (previous.XEnd - previous.XStart)
                    : right - previous.XEnd;
                double needed = wordWidth + previous.FontSize * 0.25D;
                if (free > needed + previous.FontSize * 0.1D) breaks.Add(previous);
                else slack = Math.Min(slack, Math.Max(0D, needed - free));
            }
        }
        return breaks;
    }

    // Short lines that all begin with a capital, such as the legend of a chart, are entries and no sentence.
    private static bool IsColumnOfEntries(IReadOnlyList<PdfCore.PdfLogicalTextBlock> lines) =>
        lines.Count > 2 && lines.All(static line => line.Text.Trim() is { Length: > 0 } text && char.IsUpper(text[0]) && !",;-".Contains(text[text.Length - 1]) && text.Count(static value => value == ' ') < 4);

    private static void WriteTextGroup(
        PptCore.PowerPointSlide slide,
        PdfCore.PdfLogicalPage page,
        EditableText text,
        EditablePagePlacement placement,
        SlideLinks links,
        IReadOnlyList<EditableGraphic> graphics,
        double room,
        CancellationToken cancellationToken) {
        TextGroup group = text.Group!;
        PdfCore.PdfLogicalTextBlock[] lines = group.Lines.ToArray();
        double left = group.Paragraphs.Min(static paragraph => Math.Min(paragraph.Left, paragraph.Lines.Min(static line => line.XStart))), right = lines.Max(static line => line.XEnd);
        double size = lines[0].FontSize, scale = GetEditableTypographyScale(page, placement.Scale);
        PdfCore.PdfVisualBounds visual = page.TransformBoundsToVisual(
            left, lines.Min(static line => line.BaselineY) - size * 0.3D, right, lines.Max(static line => line.BaselineY) + size * 0.9D);
        EditableBounds bounds = placement.Map(visual.Left, visual.Top, visual.Width, visual.Height);
        bool wraps = group.Paragraphs.Any(static paragraph => paragraph.Lines.Count > 1);
        double firstPitch = group.Paragraphs.Where(static paragraph => paragraph.Lines.Count > 1).Select(GetPitch).FirstOrDefault();
        HashSet<PdfCore.PdfLogicalTextBlock> breaks = FindForcedBreaks(group, left, right, out double slack);
        // Leaves room for a substituted font that runs slightly wider, less than another word would need.
        double extra = !wraps ? bounds.Width * 0.08D + size * scale
            : group.Paragraphs[0].Alignment == OfficeAlignment.Justify ? 0.5D
            // Where the author ended every line, a wider box changes none of them.
            : double.IsPositiveInfinity(slack) ? bounds.Width * 0.25D + size * scale
            : Math.Max(0.5D, Math.Min(bounds.Width * 0.02D + size * 0.2D * scale, slack * 0.5D * placement.Scale));
        double boxLeft = group.Paragraphs[0].Alignment switch {
            OfficeAlignment.Center => bounds.Left - extra / 2D,
            OfficeAlignment.Right => bounds.Left - extra,
            _ => bounds.Left
        };
        OfficeLength x = OfficeLength.Points(boxLeft), y = OfficeLength.Points(bounds.Top);
        OfficeLength width = OfficeLength.Points(bounds.Width + extra), height = OfficeLength.Points(bounds.Height + (wraps ? Math.Max(0D, firstPitch - size * 1.2D) + size * 0.3D : 0D) * scale);
        PptCore.PowerPointTextBox box = group.Kind == TextGroupKind.Title
            ? slide.AddTitle(string.Empty, x, y, width, height)
            : slide.AddTextBox(string.Empty, x, y, width, height);
        box.TextMargins(OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Zero);
        box.TextVerticalAlignment = OfficeTextVerticalAlignment.Top;
        if (!wraps) box.DisableTextWrapping();
        box.FillColor = OfficeColor.White;
        box.FillOpacity = 0D;
        box.StrokeColor = OfficeColor.White;
        box.StrokeOpacity = 0D;

        PdfCore.PdfLogicalTextBlock[] marked = wraps ? FindMarkedLineStarts(page, group, breaks, placement, links, graphics) : Array.Empty<PdfCore.PdfLogicalTextBlock>();
        if (marked.Length > 0) {
            // Text that fits at its size breaks where the page does. Shrunk text would pull words up and leave the mark on others.
            WriteParagraphs(box, page, group, breaks, left, scale, new SlideLinks { Measures = true }, cancellationToken);
            if (FitText(box, lines)) breaks.UnionWith(marked);
            box.Text = string.Empty;
        }
        WriteParagraphs(box, page, group, breaks, left, scale, links, cancellationToken);
        if (wraps) FitText(box, lines);
        else FitToRoom(box, page, lines, text.Bounds, room, placement, links, graphics);
    }

    /// <summary>
    /// Finds where the room for text that doesn't wrap ends: at other text or a picture to its right, at the edge of the
    /// area that it stands on, or at the edge of the slide.
    /// </summary>
    private static double FindRoom(EditableText text, IReadOnlyList<EditableText> texts, IReadOnlyList<EditableGraphic> graphics, double slideWidth) {
        EditableBounds bounds = text.Bounds;
        double end = bounds.Left + bounds.Width, room = Math.Max(end, slideWidth);
        foreach (EditableText other in texts) {
            if (!ReferenceEquals(other, text) && other.Bounds.Left >= end && IsLevel(other.Bounds)) room = Math.Min(room, other.Bounds.Left);
        }
        foreach (EditableGraphic graphic in graphics) {
            if (!graphic.Covers || !IsLevel(graphic.Bounds)) continue;
            double right = graphic.Bounds.Left + graphic.Bounds.Width;
            if (graphic.Bounds.Left >= end) room = Math.Min(room, graphic.Bounds.Left);
            else if (graphic.Bounds.Left <= bounds.Left && right >= end) room = Math.Min(room, right);
        }
        return room;

        bool IsLevel(EditableBounds other) =>
            Math.Min(other.Top + other.Height, bounds.Top + bounds.Height) - Math.Max(other.Top, bounds.Top) > Math.Min(other.Height, bounds.Height) * 0.3D;
    }

    /// <summary>
    /// Makes the letters of lines that don't wrap smaller when a slide shows them wider than the page does and the room
    /// that ends at <paramref name="room"/> is too small for that.
    /// </summary>
    private static void FitToRoom(
        PptCore.PowerPointTextBox box,
        PdfCore.PdfLogicalPage page,
        IReadOnlyList<PdfCore.PdfLogicalTextBlock> lines,
        EditableBounds bounds,
        double room,
        EditablePagePlacement placement,
        SlideLinks links,
        IReadOnlyList<EditableGraphic> graphics) {
        double start = lines.Min(static line => line.XStart), scale = bounds.Width / Math.Max(1D, lines.Max(static line => line.XEnd) - start);
        // Some air stays between the text and what ends its room, unless the page has less itself.
        double fitting = 1D, air = lines[0].FontSize * 0.5D * scale;
        foreach (PdfCore.PdfLogicalTextBlock line in lines) {
            double left = bounds.Left + (line.XStart - start) * scale, width = Math.Max(1D, line.XEnd - line.XStart) * scale, shown = MeasureShownWidth(line) * scale;
            // Letters need not get smaller than what keeps the width of the page.
            if (shown > width * 1.02D && left + shown > room) fitting = Math.Min(fitting, Math.Max(width, room - air - left) / shown);
        }
        // A mark that stays an object has the place and the width that its words have on the page.
        if (fitting >= 1D || lines.Any(line => HasMark(page, line, bounds.Width, placement, links, graphics))) return;
        foreach (PptCore.PowerPointTextRun run in box.Paragraphs.SelectMany(static paragraph => paragraph.Runs)) {
            if (run.FontSize is { } size) run.FontSize = OfficeLength.Points(Math.Max(1D, Math.Floor(size.ToPoints() * fitting * 10D) / 10D));
        }
    }

    // The page shows how wide a font that Office has really runs, unless it squeezes the letters, which a slide can't.
    private static double MeasureShownWidth(PdfCore.PdfLogicalTextBlock line) {
        double width = line.XEnd - line.XStart, estimate = 0D;
        bool shown = true;
        foreach (PdfCore.PdfLogicalTextRun run in line.Runs) {
            string family = ResolvePowerPointFontFamily(run.BaseFont);
            shown &= PptCore.PowerPointTextMeasure.IsOfficeFamily(family);
            estimate += PptCore.PowerPointTextMeasure.Width(run.Text, run.FontSize > 0D ? run.FontSize : line.FontSize, family, run.Bold);
        }
        if (!shown) return estimate;
        // Gaps between the words keep their width.
        return width + line.Spans.Sum(static span => Math.Abs(span.HorizontalScale) is > 0.1D and < 1D and var squeeze ? Math.Abs(span.Advance) * (1D / squeeze - 1D) : 0D);
    }

    /// <summary>
    /// Finds the lines before those that carry a mark on a part of the box: a frame or a background around some words, or a
    /// line under them. Only a break keeps such words in their place when the text around them shrinks.
    /// </summary>
    private static PdfCore.PdfLogicalTextBlock[] FindMarkedLineStarts(
        PdfCore.PdfLogicalPage page,
        TextGroup group,
        HashSet<PdfCore.PdfLogicalTextBlock> breaks,
        EditablePagePlacement placement,
        SlideLinks links,
        IReadOnlyList<EditableGraphic> graphics) {
        var found = new List<PdfCore.PdfLogicalTextBlock>();
        double left = group.Lines.Min(static line => line.XStart), right = group.Lines.Max(static line => line.XEnd);
        foreach (TextGroupParagraph paragraph in group.Paragraphs) {
            for (int index = 1; index < paragraph.Lines.Count; index++) {
                PdfCore.PdfLogicalTextBlock previous = paragraph.Lines[index - 1], line = paragraph.Lines[index];
                if (breaks.Contains(previous) || previous.NextLine != PdfCore.PdfLineJoin.Space) continue;
                if (HasMark(page, line, (right - left) * placement.Scale, placement, links, graphics)) found.Add(previous);
            }
        }
        return found.ToArray();
    }

    /// <summary>
    /// Whether a line under the words, or a frame or a background around a part of a box that is <paramref name="boxWidth"/>
    /// wide, stays an object of its own at <paramref name="line"/>.
    /// </summary>
    private static bool HasMark(
        PdfCore.PdfLogicalPage page,
        PdfCore.PdfLogicalTextBlock line,
        double boxWidth,
        EditablePagePlacement placement,
        SlideLinks links,
        IReadOnlyList<EditableGraphic> graphics) {
        if (links.IsMarked(line)) return true;
        PdfCore.PdfVisualBounds visual = page.TransformBoundsToVisual(line.XStart, line.BaselineY, line.XEnd, line.BaselineY + line.FontSize * 0.7D);
        EditableBounds letters = placement.Map(visual.Left, visual.Top, visual.Width, visual.Height);
        double widest = boxWidth * 0.8D, tolerance = letters.Height * 0.2D;
        return graphics.Any(graphic => graphic.Shape is { Shape.Kind: not OfficeShapeKind.Line } &&
            graphic.Bounds.Width < widest && graphic.Bounds.Height < letters.Height * 3.5D &&
            graphic.Bounds.Top <= letters.Top + tolerance && graphic.Bounds.Top + graphic.Bounds.Height >= letters.Top + letters.Height - tolerance &&
            Math.Min(graphic.Bounds.Left + graphic.Bounds.Width, letters.Left + letters.Width) - Math.Max(graphic.Bounds.Left, letters.Left) >= graphic.Bounds.Width * 0.6D);
    }

    private static void WriteParagraphs(
        PptCore.PowerPointTextBox box,
        PdfCore.PdfLogicalPage page,
        TextGroup group,
        HashSet<PdfCore.PdfLogicalTextBlock> breaks,
        double left,
        double scale,
        SlideLinks links,
        CancellationToken cancellationToken) {
        int baseLevel = group.Paragraphs.Min(static paragraph => paragraph.Item?.Level ?? 0);
        TextGroupParagraph? previous = null;
        double previousPitch = 0D;
        foreach (TextGroupParagraph source in group.Paragraphs) {
            cancellationToken.ThrowIfCancellationRequested();
            PptCore.PowerPointParagraph paragraph = previous == null ? box.Paragraphs[0] : box.AddParagraph();
            double fontSize = source.Lines[0].FontSize;
            // Items of one line take the pitch of the wrapped ones, so that all of them sit alike in their lines.
            TextGroupParagraph? wrapped = source.Lines.Count > 1 ? source : group.Paragraphs.FirstOrDefault(other =>
                other.Lines.Count > 1 && Math.Abs(other.Lines[0].FontSize - fontSize) <= fontSize * 0.1D);
            double pitch = wrapped == null ? fontSize * 1.2D : GetPitch(wrapped);
            paragraph.Alignment = source.Alignment;
            paragraph.LineSpacing = OfficeLineSpacing.Exact(OfficeLength.Points(pitch * scale));
            paragraph.SpacingAfter = OfficeLength.Zero;
            // An exact line keeps about a fifth of its height below the baseline.
            double gap = previous == null ? 0D : previous.Lines[previous.Lines.Count - 1].BaselineY - source.Lines[0].BaselineY - previousPitch * 0.2D - pitch * 0.8D;
            paragraph.SpacingBefore = OfficeLength.Points(Math.Max(0D, gap * scale));
            int textStart = 0;
            if (source.Item is { } item) textStart = ApplyListFormat(paragraph, source, item, previous?.Item, item.Level - baseLevel, left, scale);
            else if (source.Indent != 0D) {
                paragraph.IndentStart = OfficeLength.Points(Math.Max(0D, -source.Indent * scale));
                paragraph.FirstLineIndent = OfficeLength.Points(source.Indent * scale);
            }
            WriteLines(paragraph, source.Lines, breaks, page, textStart, fontSize, scale, links);
            previous = source;
            previousPitch = pitch;
        }
    }

    // Lines around raised or lowered text stand a little further apart, which would add up if all of them took that distance.
    private static double GetPitch(TextGroupParagraph paragraph) =>
        (paragraph.Lines[0].BaselineY - paragraph.Lines[paragraph.Lines.Count - 1].BaselineY) / (paragraph.Lines.Count - 1);

    /// <summary>
    /// Shrinks text that needs more lines than the source has, so that it stays off the text below. That happens in a
    /// font wider than the one of the page, and where divided words are whole again.
    /// </summary>
    private static bool FitText(PptCore.PowerPointTextBox box, IReadOnlyList<PdfCore.PdfLogicalTextBlock> lines) {
        double source = 0D, estimate = 0D;
        bool shown = true;
        foreach (PdfCore.PdfLogicalTextBlock line in lines) {
            // A slide has no letters squeezed in width, so such a line counts with its natural one.
            double squeeze = line.Spans.Count == 0 ? 1D : line.Spans.Max(static span => Math.Abs(span.HorizontalScale));
            // Letters set closer together than their widths, which a slide doesn't do either.
            double tight = line.Spans.Sum(static span => span.GlyphPaintedAdvances is { Count: > 0 } painted && Math.Abs(span.HorizontalScale) > 0.1D
                ? Math.Max(0D, painted.Sum() - Math.Abs(span.Advance)) : 0D);
            source += (line.XEnd - line.XStart + tight) / (squeeze > 0.1D && squeeze < 1D ? squeeze : 1D);
            foreach (PdfCore.PdfLogicalTextRun run in line.Runs) {
                string family = ResolvePowerPointFontFamily(run.BaseFont);
                shown &= PptCore.PowerPointTextMeasure.IsOfficeFamily(family);
                estimate += PptCore.PowerPointTextMeasure.Width(run.Text, run.FontSize > 0D ? run.FontSize : line.FontSize, family, run.Bold);
            }
        }
        // The page shows how wide a font that Office has really runs, which is less than the careful estimate of the measuring.
        OfficeLength width = box.Width;
        if (shown && source > 0D && estimate > source) box.Width = OfficeLength.Points(width.ToPoints() * estimate / source);
        // Words that are whole again don't break where the page breaks them, which leaves lines shorter.
        box.Width = OfficeLength.Points(box.Width.ToPoints() * 0.98D);
        double fitting = PptCore.PowerPointSlideImageRenderer.MeasureShrinkScale(box, 0D, inSteps: true);
        box.Width = width;
        box.TextAutoFitOptions = new PptCore.PowerPointTextAutoFitOptions(fitting < 1D ? fitting * 100D : null);
        return fitting < 1D;
    }

    private static void WriteLines(
        PptCore.PowerPointParagraph paragraph,
        IReadOnlyList<PdfCore.PdfLogicalTextBlock> lines,
        HashSet<PdfCore.PdfLogicalTextBlock> breaks,
        PdfCore.PdfLogicalPage page,
        int firstLineStart,
        double fallbackFontSize,
        double scale,
        SlideLinks links) {
        for (int start = 0; start < lines.Count;) {
            int end = start + 1;
            while (end < lines.Count && !breaks.Contains(lines[end - 1])) end++;
            if (start > 0) paragraph.AddLineBreak();
            WriteSegments(paragraph, PdfCore.PdfLogicalInlineText.Segment(lines.Skip(start).Take(end - start).ToArray(), page.Links,
                firstLineStart: start == 0 ? firstLineStart : 0, keepsApart: links.DrawnLinesDiffer, getRuns: links.GetRuns), fallbackFontSize, scale, links, lines, continues: start > 0);
            start = end;
        }
    }

    private static void WriteSegments(
        PptCore.PowerPointParagraph paragraph,
        IReadOnlyList<PdfCore.PdfLogicalInlineSegment> segments,
        double fallbackFontSize,
        double scale,
        SlideLinks links,
        IReadOnlyList<PdfCore.PdfLogicalTextBlock> lines,
        bool continues = false) {
        PdfCore.PdfLogicalTextRun? style = null;
        segments = DropHyphensBeforeWords(segments);
        for (int index = 0; index < segments.Count; index++) {
            PdfCore.PdfLogicalInlineSegment segment = segments[index];
            PptCore.PowerPointTextRun target;
            if (index == 0 && !continues) {
                paragraph.Text = segment.Text;
                target = paragraph.Runs[0];
            } else target = paragraph.AddText(segment.Text);
            style = segment.Run ?? style;
            if (style != null) {
                ApplyEditableTextRunStyle(target, style, fallbackFontSize, scale);
                ApplyRaisedText(target, style, lines, scale);
            }
            else target.FontSize = OfficeLength.Points(ScaleEditableFontSize(fallbackFontSize, scale));
            bool linked = segment.Link != null && links.Apply(target, segment.Link);
            if (style != null) links.ApplyDrawnLine(target, style, linked ? segment.Link : null);
        }
    }

    // A soft hyphen before a word keeps a layout program from dividing that word. PowerPoint would end a line with it.
    private static IReadOnlyList<PdfCore.PdfLogicalInlineSegment> DropHyphensBeforeWords(IReadOnlyList<PdfCore.PdfLogicalInlineSegment> segments) {
        if (!segments.Any(static segment => segment.Text.IndexOf('\u00AD') >= 0)) return segments;
        var kept = new List<PdfCore.PdfLogicalInlineSegment>();
        char previous = ' ';
        foreach (PdfCore.PdfLogicalInlineSegment segment in segments) {
            var text = new System.Text.StringBuilder(segment.Text.Length);
            foreach (char character in segment.Text) {
                if (character == '\u00AD' && char.IsWhiteSpace(previous)) continue;
                text.Append(previous = character);
            }
            if (text.Length > 0) kept.Add(new PdfCore.PdfLogicalInlineSegment(text.ToString(), segment.Run, segment.Link, segment.Quad));
        }
        return kept;
    }

    /// <summary>Raises or lowers a small mark, such as the sign of a footnote, the way the page does.</summary>
    private static void ApplyRaisedText(PptCore.PowerPointTextRun target, PdfCore.PdfLogicalTextRun run, IReadOnlyList<PdfCore.PdfLogicalTextBlock> lines, double scale) {
        if (run.SourceSpan is not { } span || lines.FirstOrDefault(line => line.Spans.Contains(span)) is not { FontSize: > 0D } line) return;
        double offset = (span.Y - line.BaselineY) / line.FontSize;
        if (run.FontSize <= 0D || run.FontSize > line.FontSize * 0.8D || Math.Abs(offset) < 0.1D || Math.Abs(offset) > 0.7D) return;
        target.BaselinePercent = Math.Round(offset * 100D);
        // PowerPoint shows raised text at two thirds of its size.
        target.FontSize = OfficeLength.Points(ScaleEditableFontSize(run.FontSize * 1.5D, scale));
    }

    /// <summary>Makes the paragraph a native list item and returns where its text starts after the printed marker.</summary>
    private static int ApplyListFormat(
        PptCore.PowerPointParagraph paragraph,
        TextGroupParagraph source,
        PdfCore.PdfLogicalListItem item,
        PdfCore.PdfLogicalListItem? previous,
        int listLevel,
        double boxLeft,
        double scale) {
        PdfCore.PdfLogicalTextBlock line = source.Lines[0];
        int level = Math.Min(8, Math.Max(0, listLevel));
        if (level > 0) paragraph.Level = level;
        if (TryGetNumberingScheme(item, out PptCore.PowerPointNumberingScheme scheme)) {
            bool continues = previous != null && previous.Level == item.Level && previous.Ordinal + 1 == item.Ordinal;
            paragraph.SetNumbered(scheme, continues ? null : item.Ordinal);
        } else {
            char mark = item.Marker[0];
            paragraph.SetBullet(item.Marker.Length == 1 && mark > ' ' && char.GetUnicodeCategory(mark) != System.Globalization.UnicodeCategory.PrivateUse ? mark : '\u2022');
        }

        PdfCore.PdfLogicalTextRun? markerRun = (source.Marker ?? line).Runs.FirstOrDefault(static run => !string.IsNullOrWhiteSpace(run.Text));
        PdfCore.PdfLogicalTextRun? textRun = line.Runs.LastOrDefault(static run => !string.IsNullOrWhiteSpace(run.Text));
        if (markerRun?.Color is { } markerColor && !markerColor.Equals(textRun?.Color)) paragraph.SetBulletColor(markerColor);

        int textStart = source.Marker == null && line.Text.StartsWith(item.Marker, StringComparison.Ordinal) ? item.Marker.Length : 0;
        while (textStart < line.Text.Length && char.IsWhiteSpace(line.Text[textStart])) textStart++;
        // Text that starts in its own run shows the real hanging indent.
        double hanging = line.FontSize * 1.2D;
        string text = line.Text.Substring(textStart);
        foreach (PdfCore.PdfTextSpan span in line.Spans) {
            string spanText = span.Text.Trim();
            if (spanText.Length == 0 || span.X <= line.XStart + 1D || !text.StartsWith(spanText, StringComparison.Ordinal)) continue;
            hanging = span.X - line.XStart;
            break;
        }
        if (source.Marker != null) hanging = line.XStart - source.Left;
        else if (source.Lines.Count > 1 && source.Lines[1].XStart > line.XStart + 1D) hanging = source.Lines[1].XStart - line.XStart;
        paragraph.IndentStart = OfficeLength.Points((source.Left - boxLeft + hanging) * scale);
        paragraph.FirstLineIndent = OfficeLength.Points(-hanging * scale);
        return textStart;
    }

    private static bool TryGetNumberingScheme(PdfCore.PdfLogicalListItem item, out PptCore.PowerPointNumberingScheme scheme) {
        scheme = default;
        PdfCore.PdfLogicalListMarker marker = item.MarkerInfo;
        if (!item.IsOrdered || marker.IncludesParentNumbers || item.Ordinal is not (>= 1 and <= 32767)) return false;
        (int style, bool supported) = (marker.Prefix, marker.Suffix) switch {
            ("", ".") => (0, true),
            ("", ")") => (1, true),
            ("(", ")") => (2, true),
            _ => (0, false)
        };
        if (!supported) return false;
        PptCore.PowerPointNumberingScheme[] schemes = item.NumberFormat switch {
            PdfCore.PdfLogicalListNumberFormat.Number => new[] { PptCore.PowerPointNumberingScheme.ArabicPeriod, PptCore.PowerPointNumberingScheme.ArabicParenR, PptCore.PowerPointNumberingScheme.ArabicParenBoth },
            PdfCore.PdfLogicalListNumberFormat.LowerLetter => new[] { PptCore.PowerPointNumberingScheme.AlphaLowerCharacterPeriod, PptCore.PowerPointNumberingScheme.AlphaLowerCharacterParenR, PptCore.PowerPointNumberingScheme.AlphaLowerCharacterParenBoth },
            PdfCore.PdfLogicalListNumberFormat.UpperLetter => new[] { PptCore.PowerPointNumberingScheme.AlphaUpperCharacterPeriod, PptCore.PowerPointNumberingScheme.AlphaUpperCharacterParenR, PptCore.PowerPointNumberingScheme.AlphaUpperCharacterParenBoth },
            PdfCore.PdfLogicalListNumberFormat.LowerRoman => new[] { PptCore.PowerPointNumberingScheme.RomanLowerCharacterPeriod, PptCore.PowerPointNumberingScheme.RomanLowerCharacterParenR, PptCore.PowerPointNumberingScheme.RomanLowerCharacterParenBoth },
            _ => new[] { PptCore.PowerPointNumberingScheme.RomanUpperCharacterPeriod, PptCore.PowerPointNumberingScheme.RomanUpperCharacterParenR, PptCore.PowerPointNumberingScheme.RomanUpperCharacterParenBoth }
        };
        scheme = schemes[style];
        return true;
    }
}
