using OfficeIMO.Visio.Legacy;
using OfficeIMO.Visio;
using OfficeIMO.Reader.FormatInternals;
using OfficeIMO.Reader.Internal.IO;

namespace OfficeIMO.Reader.Visio;

internal static partial class VisioReaderAdapter {
    internal static VisioDocument LoadForInspection(Stream stream, string sourceName, ReaderOptions options, CancellationToken cancellationToken) =>
        LoadForReader(stream, sourceName, options, new SourceMetadata(), cancellationToken);

    private static VisioDocument LoadForReader(string path, ReaderOptions options, SourceMetadata source, CancellationToken cancellationToken) {
        VisioLoadOptions? nativeOptions = CreateLoadOptions(options);
        bool requiresPolicy = nativeOptions?.PackageSecurity != null;
        FileStream? stable = requiresPolicy ? OfficeStableFileRead.TryOpen(path) : null;
        FileShare sharing = requiresPolicy ? FileShare.ReadWrite | FileShare.Delete : FileShare.Read;
        using var stream = stable ?? new FileStream(path, FileMode.Open, FileAccess.Read, sharing);
        return LoadForReader(stream, path, options, source, cancellationToken,
            allowInPlace: !requiresPolicy || stable != null);
    }
    private static VisioDocument LoadForReader(Stream stream, string sourceName, ReaderOptions readerOptions, SourceMetadata source,
        CancellationToken cancellationToken, bool allowInPlace = true) {
        cancellationToken.ThrowIfCancellationRequested();
        VisioLoadOptions? options = CreateLoadOptions(readerOptions);
        string extension = Path.GetExtension(sourceName).ToLowerInvariant();
        bool binary = extension is ".vsd" or ".vss" or ".vst";
        if (!binary && stream.CanSeek) {
            long original = stream.Position;
            try {
                stream.Position = 0;
                byte[] signature = new byte[8];
                int read = 0;
                while (read < signature.Length) { int next = stream.Read(signature, read, signature.Length - read); if (next == 0) break; read += next; }
                binary = read == 8 && signature.SequenceEqual(new byte[] { 0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1 });
            } finally { stream.Position = original; }
        }
        if (binary) {
            var binaryOptions = new VsdImportOptions();
            if (options?.Limits.MaxInputBytes is long budget) binaryOptions.Limits.MaxInputBytes = (int)Math.Min(binaryOptions.Limits.MaxInputBytes, budget);
            VisioPackageType family = extension == ".vss" ? VisioPackageType.Stencil : extension == ".vst" ? VisioPackageType.Template : VisioPackageType.Drawing;
            var result = VisioDocument.LoadLegacyBinary(stream, family, binaryOptions, cancellationToken);
            source.ImportDiagnostics = result.Report.Diagnostics;
            return result.Value;
        }
        if (extension != ".vdx" && extension != ".vsx" && extension != ".vtx")
            return OpenXmlReaderAdmission.Load(readerOptions, () => VisioDocument.Load(stream, options, cancellationToken, allowInPlace));
        VisioPackageType type = extension == ".vsx" ? VisioPackageType.Stencil : extension == ".vtx" ? VisioPackageType.Template : VisioPackageType.Drawing;
        var imported = VisioDocument.LoadLegacyXml(stream, type, options, cancellationToken);
        source.ImportDiagnostics = imported.Report.Diagnostics;
        return imported.Value;
    }
}
