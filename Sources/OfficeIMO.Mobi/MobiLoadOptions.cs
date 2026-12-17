namespace OfficeIMO.Mobi;

/// <summary>Controls how <see cref="MobiDocument.Load(Stream, MobiLoadOptions?, CancellationToken)"/> reads a book.</summary>
[PowerForge.Fluent.Fluent]
public sealed class MobiLoadOptions {
    /// <summary>Receives the report once when a load completes, including when there are no diagnostics.</summary>
    public Action<OfficeConversionReport>? OnReport { get; set; }

    /// <summary>Original file name, used for the title when the book declares none. Loading from a path uses the file name
    /// when this is null; loading from a stream uses <c>book.mobi</c>.</summary>
    public string? SourceName { get; set; }

    /// <summary>Maximum input bytes, at most 64 MiB.</summary>
    public long MaxInputBytes { get; set; } = MobiDocument.MaxInputBytes;
}
