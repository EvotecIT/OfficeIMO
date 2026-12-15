using OfficeIMO.Core.Internal;
using OfficeIMO.Epub;

namespace OfficeIMO.Mobi;

/// <summary>Writes reflowable, unencrypted EPUB documents as standalone Kindle Format 8 (AZW3) ebooks.</summary>
public static class EpubMobiConverterExtensions {
    /// <summary>Writes the EPUB as a standalone AZW3 file.</summary>
    /// <param name="book">An EPUB loaded with <see cref="EpubLoadOptions.IncludeRawHtml"/> and <see cref="EpubLoadOptions.IncludeResourceData"/>.</param>
    /// <param name="path">The AZW3 file to write.</param>
    /// <param name="options">Output limit, loss policy and file conflict policy, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the export.</param>
    /// <returns>The report, which counts chapters written and records limitations.</returns>
    /// <exception cref="NotSupportedException">The EPUB requires decryption.</exception>
    /// <exception cref="InvalidDataException">The EPUB has no chapters with retained markup, or more than the writer accepts.</exception>
    /// <exception cref="OfficeConversionException"><see cref="OfficeOutputOptions.LossPolicy"/> is <see cref="OfficeLossPolicy.Fail"/> and the report contains loss.</exception>
    public static OfficeConversionReport SaveAsAzw3(this EpubDocument book, string path, EpubAzw3ExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        EpubAzw3ExportOptions effective = EpubAzw3ExportOptions.Snapshot(options);
        byte[] bytes = Write(book, effective, out OfficeConversionReport report, cancellationToken);
        return OfficeConversionOutput.Save(report, path, bytes, effective, cancellationToken);
    }

    /// <summary>Writes the EPUB as a standalone AZW3 to a caller-owned stream, which stays open.</summary>
    /// <inheritdoc cref="SaveAsAzw3(EpubDocument, string, EpubAzw3ExportOptions?, CancellationToken)"/>
    public static OfficeConversionReport SaveAsAzw3(this EpubDocument book, Stream stream, EpubAzw3ExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        EpubAzw3ExportOptions effective = EpubAzw3ExportOptions.Snapshot(options);
        byte[] bytes = Write(book, effective, out OfficeConversionReport report, cancellationToken);
        return OfficeConversionOutput.Save(report, stream, bytes, effective, cancellationToken);
    }

    private static byte[] Write(EpubDocument book, EpubAzw3ExportOptions options, out OfficeConversionReport report, CancellationToken cancellationToken) {
        using var output = new MemoryStream();
        report = MobiWriter.WriteAzw3(book, output, options, cancellationToken);
        return output.ToArray();
    }
}
