namespace OfficeIMO.Reader;

/// <summary>
/// The source blocks that a reader joined in one chunk, in order, so that a structured projection can keep their kinds.
/// </summary>
internal sealed class ReaderChunkParts {
    private readonly string _text;
    private readonly IReadOnlyList<ReaderChunkPart> _parts;

    internal ReaderChunkParts(string text, IReadOnlyList<ReaderChunkPart> parts) {
        _text = text;
        _parts = parts;
    }

    /// <summary>The parts of a text, or null when the text was changed after it was read.</summary>
    internal IReadOnlyList<ReaderChunkPart>? Of(string? text) => string.Equals(text, _text, StringComparison.Ordinal) ? _parts : null;
}

internal sealed class ReaderChunkPart {
    internal ReaderChunkPart(string kind, string text, int? level, ReaderLocation location) {
        Kind = kind;
        Text = text;
        Level = level;
        Location = location;
    }

    internal string Kind { get; }
    /// <summary>The text of the block. The text of a heading has no Markdown markers.</summary>
    internal string Text { get; }
    internal int? Level { get; }
    /// <summary>The location of the block, with the anchor that its structured table shares.</summary>
    internal ReaderLocation Location { get; }
}
