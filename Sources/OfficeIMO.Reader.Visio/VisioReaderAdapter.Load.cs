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
        VisioLoadOptions options = CreateLoadOptions(readerOptions) ?? new VisioLoadOptions();
        string extension = Path.GetExtension(sourceName).ToLowerInvariant();
        options.PackageType = extension switch {
            ".vss" or ".vsx" => VisioPackageType.Stencil,
            ".vst" or ".vtx" => VisioPackageType.Template,
            ".vsd" or ".vdx" => VisioPackageType.Drawing,
            _ => null
        };
        // The loader reads binary and Visio 2003 XML sources by their content; only Open XML packages go through package admission.
        VisioDocument document = options.PackageType != null || IsLegacyContent(stream)
            ? VisioDocument.Load(stream, options, cancellationToken, allowInPlace)
            : OpenXmlReaderAdmission.Load(readerOptions, () => VisioDocument.Load(stream, options, cancellationToken, allowInPlace));
        if (document.ImportReport is { } imported) source.ImportDiagnostics = imported.Diagnostics;
        return document;
    }

    private static bool IsLegacyContent(Stream stream) {
        if (!stream.CanSeek) return false;
        long original = stream.Position;
        try {
            byte[] signature = new byte[8];
            int read = 0;
            while (read < signature.Length) { int next = stream.Read(signature, read, signature.Length - read); if (next == 0) break; read += next; }
            if (read == 8 && signature.SequenceEqual(new byte[] { 0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1 })) return true;
            int index = read >= 3 && signature[0] == 0xEF && signature[1] == 0xBB && signature[2] == 0xBF ? 3 : 0;
            while (index < read && signature[index] is (byte)' ' or (byte)'\t' or (byte)'\r' or (byte)'\n') index++;
            return index < read && signature[index] == (byte)'<';
        } finally { stream.Position = original; }
    }
}
