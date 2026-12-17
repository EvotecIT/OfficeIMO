namespace OfficeIMO.Fb2;

/// <summary>Controls how <see cref="Fb2Document.Load(Stream, Fb2LoadOptions?, CancellationToken)"/> reads a book.</summary>
[PowerForge.Fluent.Fluent]
public sealed class Fb2LoadOptions {
    /// <summary>Receives the report once when a load completes, including when there are no diagnostics.</summary>
    public Action<OfficeConversionReport>? OnReport { get; set; }

    /// <summary>Original file name. A name ending in <c>.fb2.zip</c> reads a single-book ZIP archive. Loading from a path
    /// uses the file name when this is null; loading from a stream uses <c>book.fb2</c>.</summary>
    public string? SourceName { get; set; }

    /// <summary>Maximum input bytes, at most 32 MiB, which is also the XML payload ceiling.</summary>
    public long MaxInputBytes { get; set; } = Fb2Document.MaxInputBytes;
}
