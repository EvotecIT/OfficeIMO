using OfficeIMO.Core.Internal;
using OfficeIMO.Legacy;
using OfficeIMO.Visio.Legacy;

namespace OfficeIMO.Visio {
    public partial class VisioDocument {
        /// <summary>Imports a bounded Visio 2003–2010 VSD drawing, VSS stencil or VST template with a loss report.</summary>
        /// <remarks>The binary source is never associated with Save. Save writes a modern package of the imported family.</remarks>
        public static OfficeConversionResult<VisioDocument, LegacyImportReport> LoadLegacyBinary(string path,
            VsdImportOptions? options = null, CancellationToken cancellationToken = default) {
            ArgumentException.ThrowIfNullOrWhiteSpace(path);
            VisioPackageType family = Path.GetExtension(path).ToLowerInvariant() switch {
                ".vsd" => VisioPackageType.Drawing, ".vss" => VisioPackageType.Stencil, ".vst" => VisioPackageType.Template,
                _ => throw new NotSupportedException("Legacy binary import supports .vsd, .vss and .vst paths.")
            };
            cancellationToken.ThrowIfCancellationRequested();
            using var stream = File.OpenRead(path);
            return LoadLegacyBinary(stream, family, options, cancellationToken);
        }

        /// <summary>Imports the binary profile from a caller-owned stream, returning the existing editable Visio model.</summary>
        /// <remarks>Seekable streams are read from the beginning and their position is restored. Nonseekable streams are read from their current position. Specify the drawing, stencil or template family explicitly when needed.</remarks>
        public static OfficeConversionResult<VisioDocument, LegacyImportReport> LoadLegacyBinary(Stream stream,
            VisioPackageType packageType = VisioPackageType.Drawing, VsdImportOptions? options = null,
            CancellationToken cancellationToken = default) {
            if (packageType is not (VisioPackageType.Drawing or VisioPackageType.Stencil or VisioPackageType.Template))
                throw new NotSupportedException("Binary import reconstructs macro-free drawing, stencil and template packages.");
            VsdImportOptions operation = (options ?? new()).Snapshot();
            byte[] bytes = OfficeStreamReader.ReadAllBytes(stream, cancellationToken, operation.Limits.MaxInputBytes);
            var codec = new VisioLegacyBinaryCodec(bytes, operation, cancellationToken);
            var xml = codec.Read();
            var normalizationReport = new VisioXmlConversionReport();
            using MemoryStream normalized = VisioLegacyXmlCodec.ToPackage(xml, packageType, normalizationReport, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            using VisioPackage package = VisioPackage.Open(normalized);
            VisioDocument document = LoadCore(package, filePath: null, cancellationToken: cancellationToken);
            LegacyImportReport report = codec.CreateReport(normalizationReport);
            cancellationToken.ThrowIfCancellationRequested();
            return new OfficeConversionResult<VisioDocument, LegacyImportReport>(document, report);
        }
    }
}
