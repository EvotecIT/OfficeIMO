using OfficeIMO.Core.Internal;
using OfficeIMO.Legacy;
using OfficeIMO.Visio.Legacy;

namespace OfficeIMO.Visio {
    public partial class VisioDocument {
        /// <summary>The OLE compound file signature that binary VSD, VSS and VST files start with.</summary>
        private static readonly byte[] CompoundSignature = { 0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1 };

        private static bool IsLegacyBinaryPath(string path) =>
            Path.GetExtension(path).ToLowerInvariant() is ".vsd" or ".vss" or ".vst";

        private static bool HasCompoundSignature(byte[] bytes, int count) =>
            count >= CompoundSignature.Length && CompoundSignature.SequenceEqual(bytes.Take(CompoundSignature.Length));

        private static VisioPackageType LegacyBinaryFamily(string? path, VisioLoadOptions options) {
            if (options.PackageType is { } requested) return requested;
            return path == null ? VisioPackageType.Drawing : Path.GetExtension(path).ToLowerInvariant() switch {
                ".vss" => VisioPackageType.Stencil, ".vst" => VisioPackageType.Template, _ => VisioPackageType.Drawing
            };
        }

        /// <summary>Reconstructs the cached model of a Visio 2003–2010 binary drawing, stencil or template as an editable document.</summary>
        private static VisioDocument LoadLegacyBinary(byte[] bytes, VisioPackageType packageType, VisioLoadOptions options,
            CancellationToken cancellationToken) {
            if (packageType is not (VisioPackageType.Drawing or VisioPackageType.Stencil or VisioPackageType.Template))
                throw new NotSupportedException("Binary import reconstructs macro-free drawing, stencil and template packages.");
            VsdImportOptions operation = VsdImportOptions.From(options.Limits ?? throw new ArgumentNullException(nameof(options.Limits)));
            if (bytes.Length > operation.Limits.MaxInputBytes)
                throw new OfficeLimitExceededException(OfficeLimitOwners.Visio, nameof(LegacyImportLimits.MaxInputBytes),
                    operation.Limits.MaxInputBytes, bytes.Length, "The binary Visio source is larger than the configured input budget.");
            var codec = new VisioLegacyBinaryCodec(bytes, operation, cancellationToken);
            var xml = codec.Read();
            var normalizationReport = new VisioXmlConversionReport();
            using MemoryStream normalized = VisioLegacyXmlCodec.ToPackage(xml, packageType, normalizationReport, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            using VisioPackage package = VisioPackage.Open(normalized);
            VisioDocument document = LoadCore(package, filePath: null, cancellationToken: cancellationToken);
            document._importReport = codec.CreateReport(normalizationReport);
            cancellationToken.ThrowIfCancellationRequested();
            return document;
        }
    }
}
