namespace OfficeIMO.Pdf;

/// <summary>The PDF/A bytes produced by conversion, or the report of why the source was refused.</summary>
internal sealed class PdfAConversionOutput {
    private readonly byte[]? _pdf;

    internal PdfAConversionOutput(byte[]? pdf, PdfAConversionReport report) {
        _pdf = pdf;
        Report = report;
    }

    internal long Length => _pdf?.LongLength ?? 0L;

    /// <summary>The converted bytes, or a <see cref="PdfAConversionException"/> listing every violation.</summary>
    internal byte[] Bytes => _pdf ?? throw new PdfAConversionException(Report);

    internal bool Succeeded => _pdf is not null;

    internal PdfAConversionReport Report { get; }
}
