namespace OfficeIMO.Reader;

/// <summary>
/// Where a picture stands inside the chunk and the source block that its location names, so that text recognized in it can be
/// put between the text before and after it. The lengths tell whether the texts are still those that the offsets count in.
/// </summary>
internal sealed class ReaderPicturePlace {
    /// <summary>The content that shows the picture, when the location of the picture is a file of its own.</summary>
    internal ReaderLocation? Owner { get; set; }

    /// <summary>The offset in the text of the source block, or -1 when only the block is known.</summary>
    internal int BlockOffset { get; private set; } = -1;
    internal int BlockLength { get; private set; }

    /// <summary>The offset in the text of the chunk, or -1 when only the chunk is known.</summary>
    internal int TextOffset { get; private set; } = -1;
    internal int TextLength { get; private set; }

    /// <summary>The offset in the Markdown of the chunk.</summary>
    internal int MarkdownOffset { get; private set; }
    internal int MarkdownLength { get; private set; }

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
