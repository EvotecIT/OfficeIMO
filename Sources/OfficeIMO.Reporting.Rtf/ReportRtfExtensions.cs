namespace OfficeIMO.Reporting.Rtf;

/// <summary>Exports evaluated reports as editable RTF documents.</summary>
public static class ReportRtfExtensions {
    /// <summary>Writes editable RTF to a caller-owned stream and returns its layout diagnostics.</summary>
    /// <remarks>
    /// Report sections reflow into paragraphs and tables. By default, reported content omissions stop the export.
    /// A seekable stream is replaced and rewound on success. A write failure can leave partial stream output.
    /// </remarks>
    public static OfficeConversionReport SaveAsRtf(this ReportResult report, Stream destination,
        OfficeConversionLossPolicy lossPolicy = OfficeConversionLossPolicy.Block, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(report);
        ArgumentNullException.ThrowIfNull(destination);
        report.Require(ReportOutputs.Rtf);
        return ReportRtfWriter.Write(report, destination, null, lossPolicy, cancellationToken);
    }

    /// <summary>Writes editable RTF atomically and returns its layout diagnostics.</summary>
    /// <remarks>The destination is preserved when the selected policy blocks a reported content omission.</remarks>
    public static OfficeConversionReport SaveAsRtf(this ReportResult report, string path,
        OfficeConversionLossPolicy lossPolicy = OfficeConversionLossPolicy.Block, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(report);
        ArgumentNullException.ThrowIfNull(path);
        string destination = Path.GetFullPath(path);
        OfficeConversionReport? conversion = null;
        report.WriteFile(destination, ReportOutputs.Rtf,
            stream => conversion = ReportRtfWriter.Write(report, stream, destination, lossPolicy, cancellationToken), cancellationToken);
        return conversion!;
    }
}
