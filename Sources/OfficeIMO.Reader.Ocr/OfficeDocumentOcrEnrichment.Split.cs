using System.Globalization;

namespace OfficeIMO.Reader;

public static partial class OfficeDocumentOcrEnrichmentExtensions {
    /// <summary>Where recognized text goes in the chunk that shows its picture.</summary>
    private readonly struct ChunkSplit {
        internal ChunkSplit(int text, int markdown, bool keepsBlock) { Text = text; Markdown = markdown; KeepsBlock = keepsBlock; }

        /// <summary>The recognized text follows the chunk.</summary>
        internal static ChunkSplit AfterChunk(bool keepsBlock = false) => new(-1, -1, keepsBlock);

        /// <summary>The offset in the text at which the chunk is split, or -1 when the recognized text follows it.</summary>
        internal int Text { get; }
        internal int Markdown { get; }

        /// <summary>The source block, such as a list item, must stay together.</summary>
        internal bool KeepsBlock { get; }
        internal bool IsInside => Text >= 0;

        /// <summary>Whether only white space of the chunk precedes the recognized text.</summary>
        internal bool IsAtStart(ReaderChunk chunk) => IsInside && string.IsNullOrWhiteSpace(chunk.Text.Substring(0, Text))
            && string.IsNullOrWhiteSpace(chunk.Markdown?.Substring(0, Markdown));
    }

    /// <summary>Finds where a chunk can be split for a picture without cutting a table, list item, link or other Markdown construct.</summary>
    private static ChunkSplit FindSplit(ReaderChunk chunk, ReaderPicturePlace? place) {
        string text = chunk.Text, markdown = chunk.Markdown ?? string.Empty;
        // The offsets count in the text that the Reader wrote.
        if (place == null || place.TextOffset < 0 || place.TextLength != text.Length || place.MarkdownLength != markdown.Length) return ChunkSplit.AfterChunk();
        int textOffset = place.TextOffset, markdownOffset = place.MarkdownOffset;
        bool keepsBlock = false;
        if (!place.IsPageEnd) markdownOffset = FindMarkdownSplit(markdown, markdownOffset, out keepsBlock);
        if (markdownOffset != place.MarkdownOffset) {
            if (string.Equals(text, markdown, StringComparison.Ordinal)) textOffset = markdownOffset;
            else if (!string.IsNullOrWhiteSpace(markdown.Substring(markdownOffset))) return ChunkSplit.AfterChunk(keepsBlock: true);
            else textOffset = text.Length;
        }
        textOffset = ReaderMarkdownSyntax.SkipSpaces(text, textOffset);
        markdownOffset = ReaderMarkdownSyntax.SkipSpaces(markdown, markdownOffset);
        return string.IsNullOrWhiteSpace(text.Substring(textOffset)) && string.IsNullOrWhiteSpace(markdown.Substring(markdownOffset))
            ? new ChunkSplit(-1, -1, keepsBlock) : new ChunkSplit(textOffset, markdownOffset, keepsBlock);
    }

    /// <summary>
    /// Finds the first offset at or after <paramref name="offset"/> where a paragraph can be put into Markdown. A paragraph is
    /// split at the picture or behind the link around it; a heading, list item, table, quotation, code or formatted text stays whole.
    /// </summary>
    private static int FindMarkdownSplit(string markdown, int offset, out bool keepsBlock) {
        keepsBlock = false;
        if (ReaderMarkdownSyntax.FindBlock(markdown, offset, out int start, out int end) == '\0') {
            int split = FindInlineSplit(markdown, ReaderMarkdownSyntax.SkipSpaces(markdown, start), offset, ReaderMarkdownSyntax.EndOfLine(markdown, offset));
            if (split >= 0) return split;
        }
        keepsBlock = true;
        return Math.Max(offset, end);
    }

    /// <summary>
    /// Returns the offset behind a link that is open at <paramref name="offset"/>, or -1 when formatted text or code is.
    /// </summary>
    /// <param name="markdown">The Markdown.</param>
    /// <param name="start">The start of the paragraph, because formatted text can start on an earlier line.</param>
    /// <param name="offset">The offset at which the text is to be split.</param>
    /// <param name="end">The end of the line that holds the offset.</param>
    private static int FindInlineSplit(string markdown, int start, int offset, int end) {
        // The open emphasis, a bit for each kind, and the open elements such as underlined text.
        int depth = 0, emphasis = 0, elements = 0;
        for (int index = start; index < end; index++) {
            if (index >= offset) {
                if (emphasis != 0 || elements != 0) return -1;
                if (depth == 0) return index;
            }
            char character = markdown[index];
            switch (character) {
                case '\\':
                    index++;
                    break;
                case '`':
                    int code = ReaderMarkdownSyntax.SkipCodeSpan(markdown, index);
                    if (index < offset && offset < code) return -1;
                    index = code - 1;
                    break;
                case '*' or '_' or '~' or '=':
                    int run = 1;
                    while (index + run < end && markdown[index + run] == character) run++;
                    char before = index == start ? ' ' : markdown[index - 1], after = index + run >= end ? ' ' : markdown[index + run];
                    // Marks between spaces are text, and so is an underscore in a word.
                    if (!(char.IsWhiteSpace(before) && char.IsWhiteSpace(after)) && !(character == '_' && char.IsLetterOrDigit(before) && char.IsLetterOrDigit(after))) {
                        emphasis ^= character switch { '*' => run & 3, '_' => (run & 3) << 2, _ => run != 2 ? 0 : character == '~' ? 16 : 32 };
                    }
                    index += run - 1;
                    break;
                case '<':
                    int close = markdown.IndexOf('>', index, end - index);
                    if (close < 0) break;
                    elements = Math.Max(0, elements + ReadElement(markdown, index + 1, close));
                    break;
                case '[':
                    depth++;
                    break;
                case ']' when depth > 0:
                    depth--;
                    if (index + 1 < end && markdown[index + 1] == '(') {
                        int link = ReaderMarkdownSyntax.FindLinkEnd(markdown, index + 1, end);
                        if (link < 0) return -1;
                        index = link - 1;
                    }
                    break;
            }
        }
        return emphasis != 0 || elements != 0 || depth != 0 ? -1 : Math.Max(offset, end);
    }

    /// <summary>Returns 1 for a tag that opens an element, -1 for one that closes it, and 0 for other text between angle brackets.</summary>
    private static int ReadElement(string markdown, int start, int end) {
        bool closes = start < end && markdown[start] == '/';
        if (closes) start++;
        int index = start;
        while (index < end && char.IsLetterOrDigit(markdown[index])) index++;
        if (index == start || !char.IsLetter(markdown[start]) || index < end && !char.IsWhiteSpace(markdown[index]) || markdown[end - 1] == '/') return 0;
        if (closes) return -1;
        return markdown.Substring(start, index - start).ToLowerInvariant() is "br" or "hr" or "img" or "wbr" ? 0 : 1;
    }

    /// <summary>
    /// A part of a chunk that was split at a picture. The first part keeps the identity and the structured content; the later ones
    /// only hold text.
    /// </summary>
    private static ReaderChunk? CutChunk(ReaderChunk chunk, int textStart, int textEnd, int markdownStart, int markdownEnd, ref int part, HashSet<string> ids) {
        string text = chunk.Text.Substring(textStart, textEnd - textStart).Trim();
        string? markdown = chunk.Markdown?.Substring(markdownStart, markdownEnd - markdownStart).Trim();
        if (text.Length == 0 && string.IsNullOrEmpty(markdown)) return null;
        ReaderChunk copy = chunk.CopyForContainer();
        copy.Text = text;
        copy.Markdown = markdown;
        copy.TokenEstimate = chunk.TokenEstimate is null ? null : Math.Max(1, (markdown ?? text).Length / 4);
        copy.ChunkHash = null; // It described the whole chunk.
        if (part++ > 0) {
            copy.Id = CreatePartId(chunk.Id, ref part, ids);
            copy.Tables = null;
            copy.Visuals = null;
            copy.FormFields = null;
            copy.Actions = null;
            copy.Warnings = null;
            copy.ContinuesPreviousChunk = false;
        }
        return copy;
    }

    /// <summary>Numbers a part. Earlier recognized text can have split the same content already.</summary>
    private static string CreatePartId(string id, ref int part, HashSet<string> ids) {
        string partId;
        while (!ids.Add(partId = id + "-part-" + part.ToString(CultureInfo.InvariantCulture))) part++;
        return partId;
    }

    /// <summary>
    /// Adds recognized blocks after those of their page, slide or sheet, and otherwise after all others, where their source block
    /// gives them their place in the reading order. A paragraph with a picture in its text is split there, also on the pages that
    /// list it. Text recognized earlier keeps its order.
    /// </summary>
    internal static IReadOnlyList<OfficeDocumentBlock> PlaceBlocks(IReadOnlyList<OfficeDocumentBlock> blocks, IReadOnlyList<OfficeDocumentBlock> recognized,
        IReadOnlyList<ReaderChunk>? chunks, Dictionary<OfficeDocumentBlock, IReadOnlyList<OfficeDocumentBlock>> replaced, SplitParts? splits = null) {
        List<(OfficeDocumentBlock Host, int Offset, OfficeDocumentBlock Text)>? inside = null;
        ILookup<int?, OfficeDocumentBlock>? hosts = null, chunkBlocks = null;
        AnchorIndex? anchors = null;
        Dictionary<OfficeDocumentBlock, (List<OfficeDocumentBlock> Before, List<OfficeDocumentBlock> After)>? beside = null;
        bool hasEarlier = blocks.Any(static block => block?.Location?.PictureOrder != null);
        foreach (OfficeDocumentBlock text in recognized) {
            (OfficeDocumentBlock Host, int Offset)? inHost = FindInHost(text, out OfficeDocumentBlock? next);
            if (hasEarlier && (inHost is not { } found || string.IsNullOrWhiteSpace(found.Host.Text.Substring(0, found.Offset))) && PutBeside(text, inHost?.Host, next)) continue;
            if (inHost is { } place) (inside ??= new()).Add((place.Host, place.Offset, text));
        }

        // Finds the block to split, or else the one that the text follows when that is known.
        (OfficeDocumentBlock Host, int Offset)? FindInHost(OfficeDocumentBlock text, out OfficeDocumentBlock? previous) {
            previous = null;
            ReaderPicturePlace? place = text.Location.PicturePlace;
            anchors ??= new AnchorIndex(AnchorChunks(chunks));
            int chunk = FindHost(text.Location, anchors, out bool precedes);
            if (chunk >= 0) {
                ReaderChunk owner = anchors[chunk].Chunk!;
                ChunkSplit split = precedes ? new ChunkSplit(0, 0, keepsBlock: false) : FindSplit(owner, place);
                chunkBlocks ??= blocks.Where(static block => block?.Location?.BlockIndex != null).ToLookup(static block => block.Location.BlockIndex);
                OfficeDocumentBlock? copy = chunkBlocks[owner.Location.BlockIndex].FirstOrDefault(block => string.Equals(block.Text, owner.Text, StringComparison.Ordinal)
                    // Recognized text can read like the text beside it.
                    && (block.Location.PictureOrder == null) == (owner.Location.PictureOrder == null)
                    && block.Location.SourceBlockIndex == owner.Location.SourceBlockIndex && IsSamePath(owner.Location, block.Location) && IsSameContainer(owner.Location, block.Location));
                if (copy != null) {
                    // The block is the chunk, so both are split alike.
                    if (place is { IsPageEnd: true }) {
                        ReaderPicturePlace.SetHost(text.Location, owner.Location);
                    } else {
                        text.Location.SourceBlockIndex = owner.Location.SourceBlockIndex;
                        text.Location.BlockIndex = owner.Location.BlockIndex;
                    }
                    if (split.IsInside) return (copy, split.Text);
                    previous = copy;
                    return null;
                }
                if (precedes || split.KeepsBlock) return null;
            }
            if (place is not { BlockOffset: >= 0 }) return null;
            hosts ??= blocks.Where(static block => block?.Location != null).ToLookup(static block => block.Location.SourceBlockIndex);
            OfficeDocumentBlock? host = hosts[text.Location.SourceBlockIndex].FirstOrDefault(block => block.Kind is "paragraph" or "figure"
                && block.Text?.Length == place.BlockLength && (place.BlockId == null || place.BlockId == block.Id) && IsSamePath(text.Location, block.Location) && IsSameContainer(text.Location, block.Location));
            if (host != null && !string.IsNullOrWhiteSpace(host.Text.Substring(place.BlockOffset))) return (host, place.BlockOffset);
            previous = host;
            return null;
        }

        // Puts the text next to that of other pictures: before a block, behind one, or at the end of the document.
        bool PutBeside(OfficeDocumentBlock text, OfficeDocumentBlock? host, OfficeDocumentBlock? previous) {
            if (text.Location.PictureOrder is not int order) return false;
            // The end of the document is only a place for text without a page, slide or sheet.
            if (host == null && previous == null && HasNumberOrName(text.Location)) return false;
            int gap = host != null ? IndexOf(host) : previous != null ? IndexOf(previous) + 1 : blocks.Count;
            return PutAt(gap) || host == null && PutAt(blocks.Count);

            int? OrderAt(int index) => index < 0 || index >= blocks.Count || blocks[index] == null ? null : PictureOrderAt(text.Location, blocks[index].Location);

            bool PutAt(int position) {
                int index = position;
                while (OrderAt(index) <= order) index++;
                if (index > position) return Add(blocks[index - 1], isBefore: false);
                while (OrderAt(index - 1) > order) index--;
                return OrderAt(index) != null && Add(blocks[index], isBefore: true);
            }

            bool Add(OfficeDocumentBlock block, bool isBefore) {
                beside ??= new();
                if (!beside.TryGetValue(block, out var texts)) beside.Add(block, texts = (new(), new()));
                (isBefore ? texts.Before : texts.After).Add(text);
                return true;
            }
        }

        int IndexOf(OfficeDocumentBlock block) {
            int index = 0;
            while (!ReferenceEquals(blocks[index], block)) index++;
            return index;
        }

        foreach (var entry in beside ?? new()) replaced.Add(entry.Key, entry.Value.Before.Append(entry.Key).Concat(entry.Value.After).ToArray());
        HashSet<string?> pdfPaths = FindPdfPaths(chunks);
        if (inside == null) return PlaceBlocks(blocks, recognized, replaced, pdfPaths);
        var ids = new HashSet<string>(blocks.Select(static block => block?.Id ?? string.Empty), StringComparer.Ordinal);

        foreach (var group in inside.GroupBy(static item => item.Host)) {
            var parts = new List<OfficeDocumentBlock>();
            int start = 0, part = 0;
            foreach (var item in group.OrderBy(static item => item.Offset)) {
                AddPart(group.Key, start, start = item.Offset);
                parts.Add(item.Text);
            }
            AddPart(group.Key, start, group.Key.Text.Length);
            replaced[group.Key] = parts;

            void AddPart(OfficeDocumentBlock host, int from, int to) {
                string text = host.Text.Substring(from, to - from).Trim();
                if (text.Length == 0) return;
                var copy = new OfficeDocumentBlock {
                    Id = part++ == 0 ? host.Id : CreatePartId(host.Id, ref part, ids),
                    Kind = host.Kind, Text = text, Level = host.Level, Marker = host.Marker, ListIndex = host.ListIndex, ListId = host.ListId,
                    Recognition = host.Recognition, Region = host.Region, Location = host.Location
                };
                parts.Add(copy);
                splits?.Blocks.Add((host, copy, from, to));
            }
        }
        return PlaceBlocks(blocks, recognized, replaced, pdfPaths);
    }

    /// <summary>The files whose blocks carry the index of the page selection. Blocks do not name the kind of their file, but chunks do.</summary>
    private static HashSet<string?> FindPdfPaths(IReadOnlyList<ReaderChunk>? chunks) =>
        new((chunks ?? Array.Empty<ReaderChunk>()).Where(static chunk => chunk?.Kind == ReaderInputKind.Pdf).Select(static chunk => chunk.Location?.Path), StringComparer.Ordinal);

    /// <summary>Puts the parts of split blocks in the place of these and adds the recognized blocks that are not among them behind their page, slide or sheet.</summary>
    private static IReadOnlyList<OfficeDocumentBlock> PlaceBlocks(IReadOnlyList<OfficeDocumentBlock>? blocks, IReadOnlyList<OfficeDocumentBlock> recognized,
        Dictionary<OfficeDocumentBlock, IReadOnlyList<OfficeDocumentBlock>> replaced, HashSet<string?> pdfPaths) {
        if (blocks == null || blocks.Count == 0 || recognized.Count == 0) return Append(blocks, recognized);
        var source = new List<OfficeDocumentBlock>(blocks.Count);
        var placed = new HashSet<OfficeDocumentBlock>();
        foreach (OfficeDocumentBlock block in blocks) {
            if (block == null || !replaced.TryGetValue(block, out IReadOnlyList<OfficeDocumentBlock>? parts)) {
                source.Add(block!);
                continue;
            }
            source.AddRange(parts);
            placed.UnionWith(parts);
        }
        var anchors = new AnchorIndex(source.Select((block, index) => new Anchor(block?.Location, pdfPaths.Contains(block?.Location?.Path), index, index + 1)).ToArray());
        var result = new List<OfficeDocumentBlock>(source.Count + recognized.Count);
        int copied = 0;
        foreach ((int position, OfficeDocumentBlock text) in recognized.Where(block => !placed.Contains(block)).Select(block => (Position: Find(block.Location), Block: block))
            .OrderBy(static entry => entry.Position)) {
            while (copied < position) result.Add(source[copied++]);
            result.Add(text);
        }
        while (copied < source.Count) result.Add(source[copied++]);
        return result;

        int Find(ReaderLocation location) => HasNumberOrName(location) ? KeepOrder(location, FindPosition(location, anchors, source.Count), anchors) : source.Count;
    }

    private static bool HasNumberOrName(ReaderLocation location) => Number(location) != null || !string.IsNullOrWhiteSpace(location.Sheet);
}
