namespace OfficeIMO.Reader;

/// <summary>
/// Where a picture stands inside the chunk and the source block that its location names, so that text recognized in it can be
/// put between the text before and after it. The lengths tell whether the texts are still those that the offsets count in.
/// </summary>
internal sealed class ReaderPicturePlace {
    /// <summary>The content that shows the picture, when the location of the picture is a file of its own.</summary>
    internal ReaderLocation? Owner { get; set; }

    /// <summary>
    /// The content without a page of its own that text of a page was put into or behind, which orders the text in the document.
    /// </summary>
    internal ReaderLocation? Host { get; private set; }

    /// <summary>The offset in the text of the source block, or -1 when only the block is known.</summary>
    internal int BlockOffset { get; private set; } = -1;
    internal int BlockLength { get; private set; }

    /// <summary>The offset in the text of the chunk, or -1 when only the chunk is known.</summary>
    internal int TextOffset { get; private set; } = -1;
    internal int TextLength { get; private set; }

    /// <summary>The offset in the Markdown of the chunk.</summary>
    internal int MarkdownOffset { get; private set; }
    internal int MarkdownLength { get; private set; }

    /// <summary>
    /// The offsets are the end of the page in a chunk that holds several pages, so they never lie inside a paragraph, and the
    /// location keeps the page although the chunk has none.
    /// </summary>
    internal bool IsPageEnd { get; private set; }

    /// <summary>The chunk and the block, when others from the same source block can have the same length.</summary>
    internal string? ChunkId { get; private set; }
    internal string? BlockId { get; private set; }

    internal ReaderPicturePlace Copy() => (ReaderPicturePlace)MemberwiseClone();

    /// <summary>Moves the place into a part of its chunk.</summary>
    internal void MoveTo(ReaderChunk part, int textOffset, int markdownOffset) {
        ChunkId = part.Id;
        TextOffset = textOffset;
        TextLength = part.Text.Length;
        MarkdownOffset = markdownOffset;
        MarkdownLength = part.Markdown?.Length ?? 0;
    }

    /// <summary>Moves the place into a part of its source block.</summary>
    internal void MoveTo(OfficeDocumentBlock part, int offset) {
        BlockId = part.Id;
        BlockOffset = offset;
        BlockLength = part.Text.Length;
    }

    /// <summary>States that the picture stands in or directly after a chunk, at the given offsets when these are known.</summary>
    internal static void SetChunk(ReaderLocation picture, ReaderChunk chunk, int textOffset = -1, int markdownOffset = -1) {
        picture.BlockIndex = chunk.Location.BlockIndex;
        if (textOffset < 0 || markdownOffset < 0) return;
        ReaderPicturePlace place = picture.PicturePlace ??= new ReaderPicturePlace();
        place.TextOffset = textOffset;
        place.TextLength = chunk.Text.Length;
        place.MarkdownOffset = markdownOffset;
        place.MarkdownLength = chunk.Markdown?.Length ?? 0;
    }

    /// <summary>States where the page of the picture ends in a chunk that holds several pages.</summary>
    internal static void SetPageEnd(ReaderLocation picture, ReaderChunk chunk, int textOffset, int markdownOffset) {
        ReaderPicturePlace place = picture.PicturePlace ??= new ReaderPicturePlace();
        place.IsPageEnd = true;
        place.MoveTo(chunk, textOffset, markdownOffset);
    }

    /// <summary>States that text of a page stands in or behind content without a page of its own.</summary>
    internal static void SetHost(ReaderLocation text, ReaderLocation host) {
        // The place is shared with the picture.
        ReaderPicturePlace place = text.PicturePlace?.Copy() ?? new ReaderPicturePlace();
        place.Host = host;
        text.PicturePlace = place;
    }

    /// <summary>States that the picture stands in the text of its source block.</summary>
    internal static void SetBlock(ReaderLocation picture, int offset, int length) {
        ReaderPicturePlace place = picture.PicturePlace ??= new ReaderPicturePlace();
        place.BlockOffset = offset;
        place.BlockLength = length;
    }

    /// <summary>
    /// Finds the chunk that holds an offset of a block whose text was cut into <paramref name="parts"/>. Their Markdown can add a
    /// mark before the text. An offset of -1 stands for the end of the block.
    /// </summary>
    internal static void SetPart(ReaderLocation picture, IReadOnlyList<ReaderChunk> parts, int offset) {
        if (parts.Count == 0) return;
        int start = 0;
        foreach (ReaderChunk part in parts) {
            int end = start + part.Text.Length;
            if (offset >= 0 && offset <= end) {
                string markdown = part.Markdown ?? string.Empty;
                if (markdown.EndsWith(part.Text, StringComparison.Ordinal)) SetChunk(picture, part, offset - start, markdown.Length - end + offset);
                else SetChunk(picture, part);
                return;
            }
            start = end;
        }
        SetChunk(picture, parts[parts.Count - 1]);
    }
}
