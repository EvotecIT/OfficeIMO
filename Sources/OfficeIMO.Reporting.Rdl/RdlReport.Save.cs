using OfficeIMO.Core.Internal;

namespace OfficeIMO.Reporting.Rdl;

public static partial class RdlReport {
    /// <summary>Writes an editable, application-bound RDL definition and returns conversion diagnostics.</summary>
    /// <remarks>
    /// The caller supplies data to the saved definition. Supported Crystal definitions are translated to RDL 2016
    /// for ReportViewer and RDL tooling. The OfficeIMO RDL reader supports a narrower layout profile.
    /// Crystal export requires <see cref="OfficeConversionLossPolicy.Allow"/> because it drops the original connections and saved rows.
    /// The conversion report identifies source bindings and behavior that the exported definition cannot preserve.
    /// A seekable stream is replaced and rewound on success.
    /// The stream stays open. Cancellation or an I/O failure during emission can leave partial output.
    /// </remarks>
    public static OfficeConversionReport Save(ReportDefinition definition, Stream destination,
        OfficeConversionLossPolicy lossPolicy = OfficeConversionLossPolicy.Block, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(destination);
        var export = RdlWriter.Build(definition, lossPolicy, cancellationToken);
        OfficeStreamWriter.WriteAllBytesWithCancellation(destination, export.Bytes, cancellationToken);
        return export.Report;
    }

    /// <summary>Writes an editable RDL definition atomically and returns conversion diagnostics.</summary>
    /// <remarks>
    /// The caller supplies data to the saved definition. Supported Crystal definitions are translated to RDL 2016
    /// for ReportViewer and RDL tooling. The OfficeIMO RDL reader supports a narrower layout profile.
    /// Crystal export requires <see cref="OfficeConversionLossPolicy.Allow"/> because it drops the original connections and saved rows.
    /// A rejected conversion preserves the existing destination.
    /// </remarks>
    public static OfficeConversionReport Save(ReportDefinition definition, string path,
        OfficeConversionLossPolicy lossPolicy = OfficeConversionLossPolicy.Block, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        string fullPath = Path.GetFullPath(path);
        var export = RdlWriter.Build(definition, lossPolicy, cancellationToken);
        OfficeFileCommit.WriteAtomically(fullPath,
            stream => OfficeStreamWriter.WriteAllBytesWithCancellation(stream, export.Bytes, cancellationToken), cancellationToken);
        return export.Report.WithOutputPath(fullPath);
    }
}
