namespace OfficeIMO.Reader.Html;

internal static partial class HtmlReaderAdapter {
    // A picture that the Markdown leaves out must not make the search read the whole document.
    private const int MaximumSkippedPictures = 64;

    /// <summary>
    /// Finds the chunk that shows each picture and the end of the picture in it. The Markdown names the pictures in document
    /// order. It can be cut anywhere when a line is longer than a chunk, so the chunks are read as one text. A picture that the
    /// Markdown leaves out follows the chunk that holds the text before it.
    /// </summary>
    internal static void PlacePictures(IReadOnlyList<ReaderChunk> chunks, IReadOnlyList<OfficeDocumentAsset> pictures,
        IReadOnlyList<OfficeDocumentBlock> blocks, Func<string, string?>? resolve = null) {
        if (chunks.Count == 0 || pictures.Count == 0) return;
        string text = chunks.Count == 1 ? chunks[0].Text : string.Concat(chunks.Select(static chunk => chunk.Text));
        var targets = FindPictureTargets(text);
        int next = 0, chunk = 0, start = 0;
        // Text that the Markdown writes differently is not found, which must not cost a search of the document for every picture.
        long searchable = 8L * text.Length;
        foreach (OfficeDocumentAsset picture in pictures) {
            string? source = picture.PayloadBytes != null ? null : resolve == null ? picture.SourceObjectId : resolve(picture.SourceObjectId ?? string.Empty);
            int end = -1;
            for (int index = next; index < Math.Min(targets.Count, next + MaximumSkippedPictures) && end < 0; index++) {
                end = MatchTarget(text, targets[index], source, picture);
                if (end >= 0) next = index + 1;
            }
            if (end < 0) {
                string before = FindTextBefore(blocks, picture.Location.SourceBlockIndex);
                for (int index = chunk, position = start; before.Length > 0 && index < chunks.Count && searchable > 0; position += chunks[index++].Text.Length) {
                    searchable -= chunks[index].Text.Length;
                    if (chunks[index].Text.IndexOf(before, StringComparison.Ordinal) < 0) continue;
                    (chunk, start) = (index, position);
                    break;
                }
                ReaderPicturePlace.SetChunk(picture.Location, chunks[chunk]);
                continue;
            }
            end = EndOfPicture(text, end);
            while (chunk < chunks.Count - 1 && end > start + chunks[chunk].Text.Length) start += chunks[chunk++].Text.Length;
            int offset = end - start;
            // The Markdown can add a title before the text.
            string markdown = chunks[chunk].Markdown ?? string.Empty;
            ReaderPicturePlace.SetChunk(picture.Location, chunks[chunk], offset,
                markdown.EndsWith(chunks[chunk].Text, StringComparison.Ordinal) ? markdown.Length - chunks[chunk].Text.Length + offset : -1);
        }
    }

    /// <summary>Returns the start of the last text in or before a block. The index of a block is its place in the list.</summary>
    private static string FindTextBefore(IReadOnlyList<OfficeDocumentBlock> blocks, int? block) {
        for (int index = Math.Min(block ?? -1, blocks.Count - 1); index >= 0; index--) {
            string text = blocks[index].Text;
            if (!string.IsNullOrWhiteSpace(text)) return text.Substring(0, Math.Min(text.Length, 40));
        }
        return string.Empty;
    }

    private static List<int> FindPictureTargets(string text) {
        var targets = new List<int>();
        int previous = 0;
        for (int index = text.IndexOf("](", StringComparison.Ordinal); index >= 0; index = text.IndexOf("](", index + 2, StringComparison.Ordinal)) {
            // A link has no picture mark before its target; the target of a picture in a link comes first.
            if (text.IndexOf("![", previous, index - previous, StringComparison.Ordinal) >= 0) targets.Add(index + 2);
            previous = index + 2;
        }
        return targets;
    }

    /// <summary>Returns the offset behind the address of a picture, or -1 when another picture is there.</summary>
    private static int MatchTarget(string text, int offset, string? source, OfficeDocumentAsset picture) {
        if (offset < text.Length && text[offset] == '<') offset++;
        if (source == null) {
            // The payload was read from the address itself.
            string scheme = "data:" + picture.MediaType;
            return string.Compare(text, offset, scheme, 0, scheme.Length, StringComparison.OrdinalIgnoreCase) == 0 ? offset + scheme.Length : -1;
        }
        source = source.Trim();
        int end = MatchAddress(text, offset, source, isEscaped: true);
        return end >= 0 || source.IndexOf('\\') < 0 ? end : MatchAddress(text, offset, source, isEscaped: false);
    }

    private static int MatchAddress(string text, int offset, string source, bool isEscaped) {
        foreach (char character in source) {
            if (isEscaped && offset < text.Length - 1 && text[offset] == '\\') offset++;
            if (offset >= text.Length) return -1;
            if (text[offset] == character) offset++;
            else if (character is ' ' or '(' or ')' && string.CompareOrdinal(text, offset, character == ' ' ? "%20" : character == '(' ? "%28" : "%29", 0, 3) == 0) offset += 3;
            else return -1;
        }
        return offset < text.Length && text[offset] is ')' or ' ' or '>' ? offset : -1;
    }

    /// <summary>Returns the offset behind the title, the closing mark and the attributes of a picture.</summary>
    private static int EndOfPicture(string text, int offset) {
        int close = text.IndexOf(')', offset), title = text.IndexOf(" \"", offset, (close < 0 ? text.Length : close) - offset, StringComparison.Ordinal);
        if (title >= 0) {
            int end = title + 2;
            while (end < text.Length && text[end] != '"') end += text[end] == '\\' ? 2 : 1;
            close = end < text.Length ? text.IndexOf(')', end) : -1;
        }
        if (close < 0) return offset;
        close++;
        int attributes = close < text.Length && text[close] == '{' ? text.IndexOf('}', close) : -1;
        return attributes < 0 ? close : attributes + 1;
    }
}
