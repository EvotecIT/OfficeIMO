namespace OfficeIMO.Mobi;

/// <summary>Controls how <see cref="MobiDocument.Load(Stream, MobiLoadOptions?, CancellationToken)"/> reads a book.</summary>
public sealed class MobiLoadOptions {
    /// <summary>Original file name, used for the title when the book declares none. Loading from a path uses the file name
    /// when this is null; loading from a stream uses <c>book.mobi</c>.</summary>
    public string? SourceName { get; set; }

    /// <summary>Maximum input bytes, capped by <see cref="MobiDocument.MaxInputBytes"/>.</summary>
    public long MaxInputBytes { get; set; } = MobiDocument.MaxInputBytes;
}
