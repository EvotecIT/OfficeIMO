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
    }

    /// <summary>Finds where a chunk can be split for a picture without cutting a table, list item, link or other Markdown construct.</summary>
    private static ChunkSplit FindSplit(ReaderChunk chunk, ReaderPicturePlace? place) {
        string text = chunk.Text, markdown = chunk.Markdown ?? string.Empty;
        // The offsets count in the text that the Reader wrote.
        if (place == null || place.TextOffset < 0 || place.TextLength != text.Length || place.MarkdownLength != markdown.Length) return ChunkSplit.AfterChunk();
        int textOffset = place.TextOffset, markdownOffset = FindMarkdownSplit(markdown, place.MarkdownOffset, out bool keepsBlock);
        if (markdownOffset != place.MarkdownOffset) {
            if (string.Equals(text, markdown, StringComparison.Ordinal)) textOffset = markdownOffset;
            else if (!string.IsNullOrWhiteSpace(markdown.Substring(markdownOffset))) return ChunkSplit.AfterChunk(keepsBlock: true);
            else textOffset = text.Length;
        }
        textOffset = SkipSpaces(text, textOffset);
        markdownOffset = SkipSpaces(markdown, markdownOffset);
        return string.IsNullOrWhiteSpace(text.Substring(textOffset)) && string.IsNullOrWhiteSpace(markdown.Substring(markdownOffset))
            ? new ChunkSplit(-1, -1, keepsBlock) : new ChunkSplit(textOffset, markdownOffset, keepsBlock);
    }

    private static int SkipSpaces(string text, int offset) {
        while (offset < text.Length && text[offset] is ' ' or '\t') offset++;
        return offset;
    }

    /// <summary>
    /// Finds the first offset at or after <paramref name="offset"/> where a paragraph can be put into Markdown. A paragraph is
    /// split at the picture or behind the link around it; a heading, list item, table, quotation or formatted text stays whole.
    /// </summary>
    private static int FindMarkdownSplit(string markdown, int offset, out bool keepsBlock) {
        keepsBlock = false;
        int start = offset == 0 ? 0 : markdown.LastIndexOf('\n', offset - 1) + 1;
        int end = EndOfLine(markdown, offset);
        char mark = BlockMark(markdown, start);
        if (mark == '\0') {
            int split = FindInlineSplit(markdown, SkipSpaces(markdown, start), offset, end);
            if (split >= 0) return split;
        }
        keepsBlock = true;
        // A table and a quotation go on with the same mark; other blocks end at a blank line or where another one starts.
        while (end < markdown.Length) {
            int next = end + 1;
            char nextMark = BlockMark(markdown, next);
            if (mark is '|' or '>' ? nextMark != mark : mark == '#' || nextMark != '\0' || SkipSpaces(markdown, next) == TrimmedEndOfLine(markdown, next)) break;
            end = EndOfLine(markdown, next);
        }
        return end;
    }

    private static int EndOfLine(string text, int offset) {
        int end = text.IndexOf('\n', offset);
        return end < 0 ? text.Length : end;
    }

    private static int TrimmedEndOfLine(string text, int offset) {
        int end = EndOfLine(text, offset);
        return end > offset && text[end - 1] == '\r' ? end - 1 : end;
    }

    /// <summary>The mark that starts the block of a line: a table, quotation, heading or list item, or none.</summary>
    private static char BlockMark(string text, int start) {
        int index = SkipSpaces(text, start);
        if (index >= text.Length) return '\0';
        char mark = text[index];
        if (mark is '|' or '>') return mark;
        int end = index + 1;
        if (mark == '#') {
            while (end < text.Length && text[end] == '#') end++;
        } else if (mark is >= '0' and <= '9') {
            while (end < text.Length && text[end] is >= '0' and <= '9') end++;
            if (end >= text.Length || text[end] is not ('.' or ')')) return '\0';
            end++;
        } else if (mark is not ('-' or '*' or '+')) {
            return '\0';
        }
        return end < text.Length && text[end] is ' ' or '\t' ? mark == '#' ? mark : '-' : '\0';
    }

    /// <summary>Returns the offset behind a link that is open at <paramref name="offset"/>, or -1 when formatted text or code is.</summary>
    private static int FindInlineSplit(string markdown, int start, int offset, int end) {
        int depth = 0, emphasis = 0;
        bool code = false;
        for (int index = start; index < end; index++) {
            if (index >= offset) {
                if (code || emphasis != 0) return -1;
                if (depth == 0) return index;
            }
            char character = markdown[index];
            if (character == '\\') index++;
            else if (character == '`') code = !code;
            else if (code) continue;
            else if (character == '*') {
                int run = 1;
                while (index + run < end && markdown[index + run] == '*') run++;
                bool isolated = (index == start || char.IsWhiteSpace(markdown[index - 1])) && (index + run >= end || char.IsWhiteSpace(markdown[index + run]));
                if (!isolated) emphasis ^= run & 3;
                index += run - 1;
            } else if (character == '[') depth++;
            else if (character == ']' && depth > 0) {
                depth--;
                if (index + 1 < end && markdown[index + 1] == '(') {
                    int close = markdown.IndexOf(')', index, end - index);
                    if (close < 0) return -1;
                    index = close;
                }
            }
        }
        return code || emphasis != 0 || depth != 0 ? -1 : Math.Max(offset, end);
    }

    /// <summary>
    /// A part of a chunk that was split at a picture. The first part keeps the identity and the structured content; the later ones
    /// only hold text.
    /// </summary>
    private static ReaderChunk? CutChunk(ReaderChunk chunk, int textStart, int textEnd, int markdownStart, int markdownEnd, ref int part) {
        string text = chunk.Text.Substring(textStart, textEnd - textStart).Trim();
        string? markdown = chunk.Markdown?.Substring(markdownStart, markdownEnd - markdownStart).Trim();
        if (text.Length == 0 && string.IsNullOrEmpty(markdown)) return null;
        ReaderChunk copy = chunk.CopyForContainer();
        copy.Text = text;
        copy.Markdown = markdown;
        copy.TokenEstimate = chunk.TokenEstimate is null ? null : Math.Max(1, (markdown ?? text).Length / 4);
        copy.ChunkHash = null; // It described the whole chunk.
        if (part++ > 0) {
            copy.Id = chunk.Id + "-part-" + part.ToString(CultureInfo.InvariantCulture);
            copy.Tables = null;
            copy.Visuals = null;
            copy.FormFields = null;
            copy.Actions = null;
            copy.Warnings = null;
            copy.ContinuesPreviousChunk = false;
        }
        return copy;
    }

    /// <summary>
    /// Adds recognized blocks after the others, where their source block gives them their place in the reading order. A paragraph
    /// with a picture in its text is split there, also on the pages that list it.
    /// </summary>
    internal static IReadOnlyList<OfficeDocumentBlock> PlaceBlocks(IReadOnlyList<OfficeDocumentBlock> blocks, IReadOnlyList<OfficeDocumentBlock> recognized,
        IReadOnlyList<ReaderChunk>? chunks, Dictionary<OfficeDocumentBlock, IReadOnlyList<OfficeDocumentBlock>> replaced) {
        List<(OfficeDocumentBlock Host, int Offset, OfficeDocumentBlock Text)>? inside = null;
        ILookup<int?, OfficeDocumentBlock>? hosts = null, chunkBlocks = null;
        IReadOnlyList<Anchor>? anchors = null;
        foreach (OfficeDocumentBlock text in recognized) {
            ReaderPicturePlace? place = text.Location.PicturePlace;
            anchors ??= AnchorChunks(chunks);
            int chunk = FindHost(text.Location, anchors, out bool precedes);
            if (chunk >= 0) {
                ReaderChunk owner = anchors[chunk].Chunk!;
                ChunkSplit split = precedes ? new ChunkSplit(0, 0, keepsBlock: false) : FindSplit(owner, place);
                chunkBlocks ??= blocks.Where(static block => block?.Location?.BlockIndex != null).ToLookup(static block => block.Location.BlockIndex);
                OfficeDocumentBlock? copy = chunkBlocks[owner.Location.BlockIndex].FirstOrDefault(block => string.Equals(block.Text, owner.Text, StringComparison.Ordinal)
                    && block.Location.SourceBlockIndex == owner.Location.SourceBlockIndex && IsSamePath(owner.Location, block.Location) && IsSameContainer(owner.Location, block.Location));
                if (copy != null) {
                    // The block is the chunk, so both are split alike.
                    text.Location.SourceBlockIndex = owner.Location.SourceBlockIndex;
                    text.Location.BlockIndex = owner.Location.BlockIndex;
                    if (split.IsInside) (inside ??= new()).Add((copy, split.Text, text));
                    continue;
                }
                if (precedes || split.KeepsBlock) continue;
            }
            if (place is not { BlockOffset: >= 0 }) continue;
            hosts ??= blocks.Where(static block => block?.Location != null).ToLookup(static block => block.Location.SourceBlockIndex);
            OfficeDocumentBlock? host = hosts[text.Location.SourceBlockIndex].FirstOrDefault(block => block.Kind is "paragraph" or "figure"
                && block.Text?.Length == place.BlockLength && IsSamePath(text.Location, block.Location) && IsSameContainer(text.Location, block.Location));
            if (host == null || string.IsNullOrWhiteSpace(host.Text.Substring(place.BlockOffset))) continue;
            (inside ??= new()).Add((host, place.BlockOffset, text));
        }
        if (inside == null) return Append(blocks, recognized);

        foreach (var group in inside.GroupBy(static item => item.Host)) {
            var parts = new List<OfficeDocumentBlock>();
            int start = 0, part = 0;
            foreach (var item in group.OrderBy(static item => item.Offset)) {
                AddPart(group.Key, start, start = item.Offset);
                parts.Add(item.Text);
            }
            AddPart(group.Key, start, group.Key.Text.Length);
            replaced.Add(group.Key, parts);

            void AddPart(OfficeDocumentBlock host, int from, int to) {
                string text = host.Text.Substring(from, to - from).Trim();
                if (text.Length == 0) return;
                parts.Add(new OfficeDocumentBlock {
                    Id = part++ == 0 ? host.Id : host.Id + "-part-" + part.ToString(CultureInfo.InvariantCulture),
                    Kind = host.Kind, Text = text, Level = host.Level, Marker = host.Marker, ListIndex = host.ListIndex, ListId = host.ListId,
                    Recognition = host.Recognition, Region = host.Region, Location = host.Location
                });
            }
        }
        return PlaceBlocks(blocks, recognized, replaced);
    }

    /// <summary>Puts the parts of split blocks in the place of these and adds the recognized blocks that are not among them.</summary>
    private static IReadOnlyList<OfficeDocumentBlock> PlaceBlocks(IReadOnlyList<OfficeDocumentBlock>? blocks, IReadOnlyList<OfficeDocumentBlock> recognized,
        Dictionary<OfficeDocumentBlock, IReadOnlyList<OfficeDocumentBlock>> replaced) {
        if (blocks == null || replaced.Count == 0) return Append(blocks, recognized);
        var result = new List<OfficeDocumentBlock>(blocks.Count + recognized.Count);
        var placed = new HashSet<OfficeDocumentBlock>();
        foreach (OfficeDocumentBlock block in blocks) {
            if (block == null || !replaced.TryGetValue(block, out IReadOnlyList<OfficeDocumentBlock>? parts)) {
                result.Add(block!);
                continue;
            }
            result.AddRange(parts);
            placed.UnionWith(parts);
        }
        result.AddRange(recognized.Where(block => !placed.Contains(block)));
        return result;
    }
}
