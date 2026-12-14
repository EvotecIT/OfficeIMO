using System.IO.Compression;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Reporting.Rdl;

public static partial class RdlReport {
    internal static (byte[] Bytes, OfficeConversionReport Report) BuildPackageArchive(ReportDocument definition,
        OfficeLossPolicy lossPolicy, CancellationToken token) {
        var package = RdlWriter.BuildPackage(definition, lossPolicy, token);
        try {
            using var output = new OfficeBoundedContentStream(RdlWriter.MaxPackageBytes);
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
