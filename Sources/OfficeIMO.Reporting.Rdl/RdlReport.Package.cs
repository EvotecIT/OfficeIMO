using System.IO.Compression;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Reporting.Rdl;

public static partial class RdlReport {
    /// <summary>Writes an editable RDL package containing the root report, linked child definitions, and their binding manifest.</summary>
    /// <remarks>
    /// The ZIP archive contains Report.rdl, the child .rdl files beside it, and Manifest.xml. Load the child reports by
    /// their manifest names. The manifest maps each child to its dataset, source columns, and link parameter names.
    /// On a child callback, read the Boolean active parameter first. Supply a typed empty dataset for inactive callbacks.
    /// When a child declares a context dataset, supply one row with a Boolean Active value of true for an active callback,
    /// and an empty Boolean Active column for an inactive callback. The context keeps static headings visible with no detail rows.
    /// For an active detail invocation, the integer detail row parameter is the zero-based detail ordinal in RDL processing order.
    /// A seekable stream is replaced and rewound on success. The stream stays open.
    /// </remarks>
    public static OfficeConversionReport SavePackage(ReportDefinition definition, Stream destination,
        OfficeConversionLossPolicy lossPolicy = OfficeConversionLossPolicy.Block, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(destination);
        var export = BuildPackageArchive(definition, lossPolicy, cancellationToken);
        OfficeStreamWriter.WriteAllBytesWithCancellation(destination, export.Bytes, cancellationToken);
        return export.Report;
    }

    /// <summary>Writes an editable RDL package atomically and returns conversion diagnostics.</summary>
    /// <remarks>Each definition is application-bound. A rejected conversion preserves the existing destination.</remarks>
    public static OfficeConversionReport SavePackage(ReportDefinition definition, string path,
        OfficeConversionLossPolicy lossPolicy = OfficeConversionLossPolicy.Block, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        string fullPath = Path.GetFullPath(path);
        var export = BuildPackageArchive(definition, lossPolicy, cancellationToken);
        OfficeFileCommit.WriteAtomically(fullPath,
            stream => OfficeStreamWriter.WriteAllBytesWithCancellation(stream, export.Bytes, cancellationToken), cancellationToken);
        return export.Report.WithOutputPath(fullPath);
    }

    private static (byte[] Bytes, OfficeConversionReport Report) BuildPackageArchive(ReportDefinition definition,
        OfficeConversionLossPolicy lossPolicy, CancellationToken token) {
        var package = RdlWriter.BuildPackage(definition, lossPolicy, token);
        try {
            using var output = new OfficeBoundedMemoryStream(RdlWriter.MaxPackageBytes);
            using (var zip = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true)) {
                foreach (var (file, bytes) in package.Reports) {
                    token.ThrowIfCancellationRequested();
                    using var part = CreatePart(zip, file);
                    OfficeStreamWriter.WriteAllBytesWithCancellation(part, bytes, token);
                }
                token.ThrowIfCancellationRequested();
                using var manifest = CreatePart(zip, "Manifest.xml");
                OfficeStreamWriter.WriteAllBytesWithCancellation(manifest, package.Manifest, token);
            }
            token.ThrowIfCancellationRequested();
            return (output.ToArray(), package.Report);
        } catch (Exception exception) when (OfficeOutputLimit.Is(exception)) {
            const string message = "The RDL archive exceeds the package size limit.";
            var failure = new OfficeDiagnostic("RDL_EXPORT_LIMIT", OfficeDiagnosticSeverity.Error, message, "RDL package",
                lossKind: OfficeConversionLossKind.Failure);
            throw new OfficeConversionException(message, new OfficeConversionReport(package.Report.Source, package.Report.Target,
                diagnostics: package.Report.Diagnostics.Append(failure)), exception);
        }
    }

    private static Stream CreatePart(ZipArchive zip, string name) {
        var entry = zip.CreateEntry(name, CompressionLevel.Optimal);
        entry.LastWriteTime = new DateTimeOffset(1980, 1, 1, 0, 0, 0, TimeSpan.Zero);
        return entry.Open();
    }
}
