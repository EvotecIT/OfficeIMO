namespace OfficeIMO.Reader;

public static partial class OfficeDocumentOcrEnrichmentExtensions {
    private const int MarkdownSearchSlack = 1024;
    private const int MaximumUnlocatedChunks = 64;

    /// <summary>Inserts every recognized chunk after the last chunk of its page, slide or sheet.</summary>
    internal static IReadOnlyList<ReaderChunk> PlaceChunks(IReadOnlyList<ReaderChunk>? existing, IReadOnlyList<ReaderChunk> recognized) {
        IReadOnlyList<ReaderChunk> source = existing ?? Array.Empty<ReaderChunk>();
        if (recognized.Count == 0) return source;
        var anchors = new List<Anchor>(source.Count);
        for (int index = 0; index < source.Count; index++) anchors.Add(new Anchor(source[index], index + 1));
        var result = new List<ReaderChunk>(source.Count + recognized.Count);
        int copied = 0;
        foreach (var (position, chunk) in OrderByPosition(recognized, static chunk => chunk.Location, anchors, source.Count)) {
            while (copied < position) result.Add(source[copied++]);
            result.Add(chunk);
        }
        while (copied < source.Count) result.Add(source[copied++]);
        return result;
    }

    /// <summary>
    /// Inserts recognized text into Markdown after the content of its page, slide or sheet. Text whose place cannot be
    /// found follows the last located content before it, or the whole document.
    /// </summary>
    internal static string PlaceMarkdown(string? markdown, IReadOnlyList<ReaderChunk>? chunks,
        IReadOnlyList<(ReaderLocation Location, string Text)> recognized) {
        string source = markdown?.TrimEnd() ?? string.Empty;
        if (recognized.Count == 0) return source;
        var builder = new System.Text.StringBuilder();
        int copied = 0;
        foreach (var (position, item) in OrderByPosition(recognized, static item => item.Location, LocateChunks(source, chunks), source.Length)) {
            AppendParagraph(builder, source.Substring(copied, position - copied));
            copied = position;
            AppendParagraph(builder, item.Text);
        }
        AppendParagraph(builder, source.Substring(copied));
        return builder.ToString();
    }

    /// <summary>Gives recognized items the order of the chunk they follow, because a container orders its parts by it.</summary>
    internal static void InheritLogicalOrder(IReadOnlyList<ReaderChunk>? chunks, IEnumerable<ReaderLocation> recognized) {
        var anchors = new List<Anchor>();
        foreach (ReaderChunk chunk in chunks ?? Array.Empty<ReaderChunk>()) {
            if (chunk?.Location?.LogicalOrder is not null) anchors.Add(new Anchor(chunk, anchors.Count));
        }
        if (anchors.Count == 0) return;
        foreach (ReaderLocation location in recognized) {
            if (location.LogicalOrder is not null || string.IsNullOrWhiteSpace(location.Path)) continue;
            int anchor = FindPosition(location, anchors, end: -1, atFollowing: true);
            if (anchor >= 0) location.LogicalOrder = anchors[anchor].Location!.LogicalOrder;
        }
    }

    private static void AppendParagraph(System.Text.StringBuilder builder, string text) {
        // Leading spaces can be meaningful in Markdown; only the blank lines between parts are rewritten.
        string part = text.TrimEnd().TrimStart('\r', '\n');
        if (part.Length == 0) return;
        if (builder.Length > 0) builder.Append("\n\n");
        builder.Append(part);
    }

    private static IEnumerable<(int Position, T Item)> OrderByPosition<T>(IReadOnlyList<T> items, Func<T, ReaderLocation> location,
        IReadOnlyList<Anchor> anchors, int end) =>
        items.Select(item => (Position: FindPosition(location(item), anchors, end), Item: item)).OrderBy(static entry => entry.Position);

    private static int FindPosition(ReaderLocation location, IReadOnlyList<Anchor> anchors, int end, bool atFollowing = false) {
        for (int index = anchors.Count - 1; index >= 0; index--) {
            Anchor anchor = anchors[index];
            if (IsSamePath(location, anchor.Location) && IsSameContainer(location, anchor.Location)
                && (Occurrence(location, anchor) is not int occurrence || occurrence == anchor.Occurrence)) return anchor.End;
        }
        if (Number(location) is not int number) return end;
        // The page itself has no located content, so its text goes between the pages around it.
        int before = -1, later = -1;
        for (int index = 0; index < anchors.Count; index++) {
            Anchor anchor = anchors[index];
            if (!IsSamePath(location, anchor.Location) || Number(anchor.Location) is not int other) continue;
            bool precedes = Occurrence(location, anchor) is int occurrence ? anchor.Occurrence < occurrence : other < number;
            if (precedes) before = anchor.End;
            else if (later < 0) later = index;
        }
        if (before >= 0 || later < 0) return before >= 0 ? before : end;
        return atFollowing ? anchors[later].End : later == 0 ? 0 : anchors[later - 1].End;
    }

    /// <summary>A chunk of the document and the position that text placed after it takes.</summary>
    private readonly struct Anchor {
        internal Anchor(ReaderChunk? chunk, int end) {
            Location = chunk?.Location;
            End = end;
            // A PDF page can be selected more than once. Its chunks and OCR candidates carry the index of the selection there;
            // elsewhere the index counts blocks.
            Occurrence = chunk?.Kind == ReaderInputKind.Pdf && Location?.PageNumber is not null ? Location.SourceBlockIndex : null;
        }
        internal ReaderLocation? Location { get; }
        internal int End { get; }
        internal int? Occurrence { get; }
    }

    private static int? Occurrence(ReaderLocation location, Anchor anchor) =>
        anchor.Occurrence is null || location.PageNumber is null ? null : location.SourceBlockIndex;

    private static int? Number(ReaderLocation? location) => location?.PageNumber ?? location?.Slide;

    private static bool IsSamePath(ReaderLocation location, ReaderLocation? other) =>
        string.IsNullOrWhiteSpace(location.Path) || string.IsNullOrWhiteSpace(other?.Path)
        || string.Equals(location.Path, other!.Path, StringComparison.Ordinal);

    /// <summary>
    /// Finds where the Markdown of each chunk ends in the document Markdown, which holds the chunks in order. Content that is
    /// not found word for word ends where the next located chunk starts.
    /// </summary>
    private static IReadOnlyList<Anchor> LocateChunks(string markdown, IReadOnlyList<ReaderChunk>? chunks) {
        var located = new List<Anchor>();
        var unlocated = new List<ReaderChunk>();
        int cursor = 0;
        int skipped = 0;
        foreach (ReaderChunk chunk in chunks ?? Array.Empty<ReaderChunk>()) {
            string? text = chunk?.Markdown?.Trim();
            if (string.IsNullOrEmpty(text)) continue;
            int start = -1, end = -1;
            if (unlocated.Count <= MaximumUnlocatedChunks) {
                int limit = (int)Math.Min(markdown.Length, (long)cursor + text!.Length + skipped + MarkdownSearchSlack);
                start = FindChunk(markdown, text, cursor, limit, out end);
            }
            if (start < 0) {
                if (unlocated.Count <= MaximumUnlocatedChunks && FindFirstLine(markdown, text!, cursor) is int line && line >= 0) {
                    // Its end is unknown, for example because a footnote goes on over the next page, but what precedes it ends here.
                    AddUnlocated(line);
                    cursor = line;
                }
                unlocated.Add(chunk!);
                skipped = (int)Math.Min(int.MaxValue / 2, (long)skipped + text!.Length);
                continue;
            }
            // Text placed before this chunk must not split its first line, which can start with a list or quote mark.
            int lineStart = start == 0 ? 0 : Math.Max(cursor, markdown.LastIndexOf('\n', start - 1) + 1);
            AddUnlocated(lineStart);
            cursor = end;
            skipped = 0;
            located.Add(new Anchor(chunk, cursor));
        }
        AddUnlocated(markdown.Length);
        return located;

        void AddUnlocated(int position) {
            foreach (ReaderChunk chunk in unlocated) located.Add(new Anchor(chunk, position));
            unlocated.Clear();
        }
    }

    /// <summary>
    /// Finds the Markdown of a chunk. A page rendered on its own labels its footnotes <c>[^page-number]</c>, while the document
    /// numbers them <c>[^number]</c>, so the labels are compared by their place only.
    /// </summary>
    private static int FindChunk(string markdown, string text, int start, int limit, out int end) {
        string[] parts = PageFootnoteLabel.Split(text);
        for (int from = start; from < limit;) {
            int index = markdown.IndexOf(parts[0].Length > 0 ? parts[0] : "[^", from, limit - from, StringComparison.Ordinal);
            if (index < 0) break;
            int position = index + parts[0].Length;
            int part = 1;
            while (part < parts.Length && SkipFootnoteLabel(markdown, ref position)
                && string.CompareOrdinal(markdown, position, parts[part], 0, parts[part].Length) == 0) {
                position += parts[part++].Length;
            }
            if (part == parts.Length) {
                end = position;
                return index;
            }
            from = index + 1;
        }
        end = -1;
        return -1;
    }

    /// <summary>Finds a whole line of the document that equals the first line of a chunk.</summary>
    private static int FindFirstLine(string markdown, string text, int start) {
        int length = text.IndexOf('\n');
        string line = (length < 0 ? text : text.Substring(0, length)).TrimEnd();
        int limit = (int)Math.Min(markdown.Length, (long)start + line.Length + MarkdownSearchSlack);
        for (int from = start; from < limit;) {
            int index = FindChunk(markdown, line, from, limit, out int end);
            if (index < 0) return -1;
            if ((index == 0 || markdown[index - 1] == '\n') && (end == markdown.Length || markdown[end] is '\r' or '\n')) return index;
            from = index + 1;
        }
        return -1;
    }

    private static bool SkipFootnoteLabel(string markdown, ref int position) {
        int index = position;
        if (string.CompareOrdinal(markdown, index, "[^", 0, 2) != 0) return false;
        index += 2;
        int digits = index;
        while (index < markdown.Length && (markdown[index] is >= '0' and <= '9' or '-')) index++;
        if (index == digits || index >= markdown.Length || markdown[index] != ']') return false;
        position = index + 1;
        return true;
    }

    private static readonly System.Text.RegularExpressions.Regex PageFootnoteLabel =
        new(@"\[\^[0-9]+-[0-9]+\]", System.Text.RegularExpressions.RegexOptions.CultureInvariant);
}
