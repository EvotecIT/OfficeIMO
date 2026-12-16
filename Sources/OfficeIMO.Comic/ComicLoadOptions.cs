namespace OfficeIMO.Comic;

/// <summary>Controls how <see cref="ComicDocument"/> reads a comic archive.</summary>
public sealed class ComicLoadOptions {
    /// <summary>Receives the report once when a load completes, including when there are no diagnostics.</summary>
    public Action<OfficeConversionReport>? OnReport { get; set; }

    /// <summary>Original file name. Its extension selects the container: <c>.cbt</c> reads TAR, <c>.cb7</c> reads 7z, and
    /// <c>.cbr</c> accepts ZIP, 7z, supported RAR5 or single-volume stored legacy RAR content. Loading from a path uses the file
    /// name when this is null; loading from a stream uses <c>comic.cbz</c>, and a RAR5 volume set uses <c>comic.cbr</c>.</summary>
    public string? SourceName { get; set; }

    /// <summary>Maximum compressed input bytes, 128 MiB by default; CBT, CB7 and RAR-backed CBR accept a higher explicit limit.</summary>
    public long MaxInputBytes { get; set; } = ComicDocument.MaxInputBytes;

    /// <summary>Password for a comic with supported archive encryption.</summary>
    public string? Password { get; set; }
}
