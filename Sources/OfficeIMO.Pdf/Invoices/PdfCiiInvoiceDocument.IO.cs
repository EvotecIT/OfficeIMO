#pragma warning disable RS0026 // Path and stream saves share the document save shape: optional options, then the token.
namespace OfficeIMO.Pdf;

public sealed partial class PdfCiiInvoiceDocument {
    /// <summary>Loads existing CII invoice XML from a file, applying the same limits as byte-array loading.</summary>
    public static PdfCiiInvoiceDocument Load(string path) {
        Guard.NotNull(path, nameof(path));
        using (var stream = File.OpenRead(path)) {
            return Load(stream);
        }
    }

    /// <summary>
    /// Loads existing CII invoice XML from the stream's current position to its end.
    /// Reads at most the size limit plus one byte and leaves the caller's stream open.
    /// </summary>
    public static PdfCiiInvoiceDocument Load(Stream stream) {
        return new PdfCiiInvoiceDocument(OfficeIMO.Internal.Invoicing.InvoicePreservedXml.Load(stream));
    }

    /// <summary>Saves the stored XML bytes to a file.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written. The XML is written unchanged.</returns>
    public OfficeConversionReport Save(string path, PdfCiiInvoiceSaveOptions? options = null, CancellationToken cancellationToken = default) {
        Guard.NotNull(path, nameof(path));
        options = PdfCiiInvoiceSaveOptions.Snapshot(options);
        return OfficeIMO.Core.Internal.OfficeOutputBytes.SaveToPath("CII", path, options, 1, _ => _source.ToBytes(), cancellationToken, requireAtomicReplacement: true);
    }

    /// <summary>Writes the stored XML bytes to a stream, which stays open. A seekable stream is truncated first and rewound afterwards.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written. The XML is written unchanged.</returns>
    public OfficeConversionReport Save(Stream stream, PdfCiiInvoiceSaveOptions? options = null, CancellationToken cancellationToken = default) {
        Guard.NotNull(stream, nameof(stream));
        options = PdfCiiInvoiceSaveOptions.Snapshot(options);
        return OfficeIMO.Core.Internal.OfficeOutputBytes.SaveToStream("CII", stream, options, 1, _ => _source.ToBytes(), cancellationToken);
    }

    /// <summary>Asynchronously saves the stored XML bytes to a file.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written. The XML is written unchanged.</returns>
    public Task<OfficeConversionReport> SaveAsync(string path, PdfCiiInvoiceSaveOptions? options = null, CancellationToken cancellationToken = default) {
        Guard.NotNull(path, nameof(path));
        options = PdfCiiInvoiceSaveOptions.Snapshot(options);
        return OfficeIMO.Core.Internal.OfficeOutputBytes.SaveToPathAsync("CII", path, options, 1, _ => _source.ToBytes(), cancellationToken, requireAtomicReplacement: true);
    }

    /// <summary>Asynchronously writes the stored XML bytes to a stream and leaves the stream open.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written. The XML is written unchanged.</returns>
    public Task<OfficeConversionReport> SaveAsync(Stream stream, PdfCiiInvoiceSaveOptions? options = null, CancellationToken cancellationToken = default) {
        Guard.NotNull(stream, nameof(stream));
        options = PdfCiiInvoiceSaveOptions.Snapshot(options);
        return OfficeIMO.Core.Internal.OfficeOutputBytes.SaveToStreamAsync("CII", stream, options, 1, _ => _source.ToBytes(), cancellationToken);
    }

    /// <summary>Returns a copy of the stored XML bytes.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the call.</param>
    public byte[] ToBytes(PdfCiiInvoiceSaveOptions? options = null, CancellationToken cancellationToken = default) {
        if (options?.OnReport is { } onReport) return OfficeIMO.Core.Internal.OfficeReportDelivery.Bytes(onReport, output => Save(output, options, cancellationToken));
        cancellationToken.ThrowIfCancellationRequested();
        options = PdfCiiInvoiceSaveOptions.Snapshot(options);
        return OfficeIMO.Core.Internal.OfficeOutputBytes.Check(_source.ToBytes(), options);
    }
}
