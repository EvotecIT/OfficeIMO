namespace OfficeIMO.Reader;

public static partial class OfficeDocumentOcrEnrichmentExtensions {
    private const int MarkdownSearchSlack = 1024;
    private const int MaximumUnlocatedChunks = 64;

    /// <summary>
    /// Inserts every recognized chunk where its picture stands, or after the last chunk of its page, slide or sheet when only that
    /// is known. A chunk with text on both sides of a picture is split.
    /// </summary>
    internal static IReadOnlyList<ReaderChunk> PlaceChunks(IReadOnlyList<ReaderChunk>? existing, IReadOnlyList<ReaderChunk> recognized, SplitParts? splits = null) {
        IReadOnlyList<ReaderChunk> source = existing ?? Array.Empty<ReaderChunk>();
        if (recognized.Count == 0) return source;
        var anchors = new AnchorIndex(AnchorChunks(source));
        var result = new List<ReaderChunk>(source.Count + recognized.Count);
        int copied = 0, textStart = 0, markdownStart = 0, part = 0;
        bool followsRecognized = false;
        HashSet<string>? ids = null;
        foreach ((int position, ChunkSplit split, ReaderChunk chunk) in recognized.Select(Find).OrderBy(static entry => entry.Position).ThenBy(static entry => entry.Split.IsInside ? entry.Split.Markdown : int.MaxValue).ThenBy(static entry => entry.Split.Text)) {
            while (copied < (split.IsInside ? position - 1 : position)) CopyRest();
            if (split.IsInside) {
                Cut(source[copied], split.Text, split.Markdown);
                (textStart, markdownStart) = (split.Text, split.Markdown);
            }
            result.Add(chunk);
            followsRecognized = true;
        }
        while (copied < source.Count) CopyRest();
        return result;

        (int Position, ChunkSplit Split, ReaderChunk Chunk) Find(ReaderChunk chunk) {
            int host = FindHost(chunk.Location, anchors, out bool precedes);
            if (host < 0) return (KeepOrder(chunk.Location, FindPosition(chunk.Location, anchors, source.Count), anchors), ChunkSplit.AfterChunk(), chunk);
            // Chunks and blocks can count their source blocks differently.
            if (chunk.Location.PicturePlace is not { IsPageEnd: true }) chunk.Location.SourceBlockIndex = source[host].Location.SourceBlockIndex;
            splits?.AddHost(source[host]);
            ChunkSplit split = precedes ? ChunkSplit.AfterChunk() : FindSplit(source[host], chunk.Location.PicturePlace);
            if (!split.IsInside) return (KeepOrder(chunk.Location, precedes ? host : host + 1, anchors), split, chunk);
            // At the start of the chunk, text recognized before can stand in front of it.
            int position = split.IsAtStart(source[host]) ? KeepOrder(chunk.Location, host, anchors) : host;
            return position < host ? (position, ChunkSplit.AfterChunk(), chunk) : (host + 1, split, chunk);
        }

        void CopyRest() {
            ReaderChunk chunk = source[copied++];
            if (textStart == 0 && markdownStart == 0 && part == 0) Copy(chunk);
            else Cut(chunk, chunk.Text.Length, chunk.Markdown?.Length ?? 0);
            textStart = markdownStart = part = 0;
        }

        void Cut(ReaderChunk chunk, int textEnd, int markdownEnd) {
            ids ??= new HashSet<string>(source.Select(static item => item?.Id ?? string.Empty), StringComparer.Ordinal);
            ReaderChunk? cut = CutChunk(chunk, textStart, textEnd, markdownStart, markdownEnd, ref part, ids);
            if (cut != null) splits?.AddPart(chunk, cut, textStart, textEnd, markdownStart, markdownEnd);
            Copy(cut);
        }

        void Copy(ReaderChunk? chunk) {
            if (chunk == null) return;
            if (followsRecognized && chunk.ContinuesPreviousChunk) {
                // It continued the text before the recognized text.
                chunk = chunk.CopyForContainer();
                chunk.ContinuesPreviousChunk = false;
            }
            result.Add(chunk);
            followsRecognized = false;
        }
    }

    /// <summary>
    /// Moves a position behind or before the text of other pictures that was recognized earlier and stands there, so that the
    /// texts keep the order of the pictures.
    /// </summary>
    private static int KeepOrder(ReaderLocation location, int position, AnchorIndex anchors) {
        if (location.PictureOrder is not int order) return position;
        int next = anchors.FindStart(position), result = position;
        for (int index = next; index < anchors.Count && OrderAt(index) <= order; index++) result = anchors[index].End;
        if (result != position) return result;
        for (int index = next - 1; index >= 0 && OrderAt(index) > order; index--) result = anchors[index].Start;
        return result;

        int? OrderAt(int index) => anchors[index].Start < 0 ? null : PictureOrderAt(location, anchors[index].Location);
    }

    /// <summary>
    /// The order of the picture whose recognized text has a location in the same page, slide, sheet or file, or null. In a chunk
    /// that holds several pages the texts of these pages can meet as well.
    /// </summary>
    private static int? PictureOrderAt(ReaderLocation location, ReaderLocation? other) =>
        other?.PictureOrder != null && string.Equals(location.Path, other.Path, StringComparison.Ordinal)
        && (location.PicturePlace is { IsPageEnd: true } || IsSameContainer(location, other)) ? other.PictureOrder : null;

    private static IReadOnlyList<Anchor> AnchorChunks(IReadOnlyList<ReaderChunk>? chunks) {
        var anchors = new List<Anchor>(chunks?.Count ?? 0);
        for (int index = 0; index < chunks?.Count; index++) anchors.Add(new Anchor(chunks[index], index, index + 1));
        return anchors;
    }

    /// <summary>
    /// Finds the chunk that shows a picture whose location names it: the last one up to that index, because pictures without a
    /// text of their own have no chunk. When <paramref name="precedes"/> is true, the picture stands before the returned chunk.
    /// </summary>
    private static int FindHost(ReaderLocation location, AnchorIndex anchors, out bool precedes) {
        precedes = false;
        if (location.PicturePlace is { IsPageEnd: true } end) return FindPageEndHost(location, end, anchors);
        if (location.BlockIndex is not int block) return -1;
        int next = -1, last = -1;
        string? id = location.PicturePlace?.ChunkId;
        for (int index = anchors.Count - 1; index >= 0; index--) {
            Anchor anchor = anchors[index];
            if (anchor.Occurrence is not null || anchor.Location?.BlockIndex is not int other || !IsSamePath(location, anchor.Location) || !IsSameContainer(location, anchor.Location)) continue;
            if (other <= block) {
                if (id == null || string.Equals(anchor.Chunk!.Id, id, StringComparison.Ordinal)) return index;
                if (last < 0) last = index;
            }
            next = index;
        }
        if (last >= 0) return last;
        precedes = next >= 0;
        return next;
    }

    /// <summary>Finds the chunk without a page of its own in which the page of a picture ends, also when a container copied it under another identity.</summary>
    private static int FindPageEndHost(ReaderLocation location, ReaderPicturePlace place, AnchorIndex anchors) {
        int copy = -1, last = -1;
        for (int index = 0; index < anchors.Count; index++) {
            if (anchors[index].Chunk is not ReaderChunk chunk || chunk.Location?.PictureOrder != null || Number(chunk.Location) != null || !IsSamePath(location, chunk.Location)) continue;
            if (string.Equals(chunk.Id, place.ChunkId, StringComparison.Ordinal)) return index;
            if (copy < 0 && place.TextLength == chunk.Text.Length && place.MarkdownLength == (chunk.Markdown?.Length ?? 0)) copy = index;
            if (string.Equals(location.Path, chunk.Location?.Path, StringComparison.Ordinal)) last = index;
        }
        return copy >= 0 ? copy : last;
    }

    /// <summary>
    /// Inserts recognized text into Markdown where its picture stands, or after the content of its page, slide or sheet when only
    /// that is known. Text whose place cannot be found follows the last located content before it, or the whole document.
    /// </summary>
    internal static string PlaceMarkdown(string? markdown, IReadOnlyList<ReaderChunk>? chunks,
        IReadOnlyList<(ReaderLocation Location, string Text)> recognized) {
        string source = markdown?.TrimEnd() ?? string.Empty;
        if (recognized.Count == 0) return source;
        var builder = new System.Text.StringBuilder();
        int copied = 0;
        var anchors = new AnchorIndex(LocateChunks(source, chunks));
        foreach (var (position, item) in recognized.Select(item => (Position: FindMarkdownPosition(source, item.Location, anchors), Item: item))
            .OrderBy(static entry => entry.Position)) {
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
            if (chunk?.Location?.LogicalOrder is not null) anchors.Add(new Anchor(chunk, -1, anchors.Count));
        }
        if (anchors.Count == 0) return;
        var index = new AnchorIndex(anchors);
        foreach (ReaderLocation location in recognized) {
            if (location.LogicalOrder is not null || string.IsNullOrWhiteSpace(location.Path)) continue;
            int anchor = FindPosition(location, index, end: -1, atFollowing: true);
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

    private static int FindMarkdownPosition(string markdown, ReaderLocation location, AnchorIndex anchors) {
        int host = FindHost(location, anchors, out bool precedes);
        if (host < 0) return KeepOrder(location, FindPosition(location, anchors, markdown.Length), anchors);
        Anchor anchor = anchors[host];
        if (precedes) {
            int previous = host == 0 ? 0 : anchors[host - 1].End;
            return KeepOrder(location, anchor.Start <= 0 ? previous : Math.Max(previous, markdown.LastIndexOf('\n', anchor.Start - 1) + 1), anchors);
        }
        if (!anchor.IsExact || FindSplit(anchor.Chunk!, location.PicturePlace) is not { IsInside: true } split) return KeepOrder(location, anchor.End, anchors);
        if (split.IsAtStart(anchor.Chunk!) && KeepOrder(location, anchor.Start, anchors) is int position && position < anchor.Start) return position;
        string text = anchor.Chunk!.Markdown!;
        int leading = text.Length - text.TrimStart().Length;
        return Math.Max(anchor.Start, Math.Min(anchor.End, anchor.Start + split.Markdown - leading));
    }

    private static int FindPosition(ReaderLocation location, AnchorIndex anchors, int end, bool atFollowing = false) {
        int same = anchors.FindLast(location);
        if (same >= 0) return anchors[same].End;
        if (Number(location) is null) return end;
        // The page itself has no located content, so its text goes between the pages around it.
        (int before, int later) = anchors.FindAround(location);
        if (before >= 0 || later < 0) return before >= 0 ? anchors[before].End : end;
        return atFollowing ? anchors[later].End : later == 0 ? 0 : anchors[later - 1].End;
    }

    /// <summary>A chunk or block of the document and the positions that text placed before and after it takes.</summary>
    private readonly struct Anchor {
        internal Anchor(ReaderChunk? chunk, int start, int end, bool isExact = false)
            : this(chunk?.Location, chunk?.Kind == ReaderInputKind.Pdf, start, end) {
            Chunk = chunk;
            IsExact = isExact;
        }

        internal Anchor(ReaderLocation? location, bool isPdf, int start, int end) {
            Chunk = null;
            Location = location;
            Start = start;
            End = end;
            IsExact = false;
            // A PDF page can be selected more than once. Its chunks and OCR candidates carry the index of the selection there;
            // elsewhere the index counts blocks.
            Occurrence = isPdf && location?.PageNumber is not null ? location.SourceBlockIndex : null;
        }
        internal ReaderChunk? Chunk { get; }
        internal ReaderLocation? Location { get; }

        /// <summary>The position of the chunk itself, or -1 when it is unknown.</summary>
        internal int Start { get; }
        internal int End { get; }

        /// <summary>The Markdown between the positions is that of the chunk, word for word.</summary>
        internal bool IsExact { get; }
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
            located.Add(new Anchor(chunk, start, cursor, isExact: end - start == text!.Length));
        }
        AddUnlocated(markdown.Length);
        return located;

        void AddUnlocated(int position) {
            foreach (ReaderChunk chunk in unlocated) located.Add(new Anchor(chunk, -1, position));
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
