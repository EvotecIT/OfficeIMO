using OfficeIMO.Provenance;
using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;

namespace OfficeIMO.Epub;

public sealed partial class EpubDocument {
    /// <summary>Inspects C2PA and IPTC provenance in an EPUB package and its supported embedded images.</summary>
    internal static OfficeProvenanceReport InspectProvenance(string filePath, OfficeProvenanceOptions? options = null) {
        ArgumentException.ThrowIfNullOrWhiteSpace(filePath);
        options ??= new OfficeProvenanceOptions();
        string fullPath = Path.GetFullPath(filePath);
        byte[] data;
        using (Stream stream = File.OpenRead(fullPath)) data = OfficeProvenanceBinary.ReadBounded(stream, options.MaxAssetBytes, options.CancellationToken);
        return InspectProvenance(data, fullPath, options);
    }

    /// <summary>Validates and inspects encoded EPUB package bytes without accessing the filesystem.</summary>
    internal static OfficeProvenanceReport InspectProvenance(byte[] packageBytes, string fileName = "publication.epub", OfficeProvenanceOptions? options = null) {
        ArgumentNullException.ThrowIfNull(packageBytes);
        options ??= new OfficeProvenanceOptions();
        if (packageBytes.LongLength > options.MaxAssetBytes) throw new OfficeLimitExceededException("provenance", "MaxAssetBytes", options.MaxAssetBytes, message: "The package exceeds the inspection byte limit.");
        ValidatePackage(packageBytes, fileName, options);
        return OfficeProvenanceInspector.Inspect(packageBytes, fileName, options);
    }

    /// <summary>Removes selected provenance and atomically writes an EPUB package.</summary>
    public static OfficeProvenanceRemovalResult RemoveProvenance(
        string inputPath,
        string outputPath,
        OfficeProvenanceRemovalOptions? options = null) =>
        OfficeProvenancePackageMutation.RemoveFile(
            inputPath,
            outputPath,
            options,
            StripPackageSignatures,
            HasPackageSignatures,
            ValidatePackage,
            removeOpcManifestReferences: false,
            validateOpcMetadata: false);

    /// <summary>Removes selected provenance from encoded EPUB package bytes.</summary>
    public static OfficeProvenanceRemovalResult RemoveProvenance(
        byte[] packageBytes,
        string fileName = "publication.epub",
        OfficeProvenanceRemovalOptions? options = null) =>
        OfficeProvenancePackageMutation.Remove(
            packageBytes,
            fileName,
            options,
            StripPackageSignatures,
            HasPackageSignatures,
            ValidatePackage,
            removeOpcManifestReferences: false,
            validateOpcMetadata: false);

    private static void ValidatePackage(byte[] data, string fileName, OfficeProvenanceOptions options) {
        if (!string.Equals(Path.GetExtension(fileName), ".epub", StringComparison.OrdinalIgnoreCase)) {
            throw new NotSupportedException("The filename extension is not the OfficeIMO-owned EPUB format.");
        }
        OfficeProvenanceZip.ValidateMimetypeEntry(data, "application/epub+zip", options.MaxContainerEntries);
        using var input = new MemoryStream(data, writable: false);
        using var archive = new ZipArchive(input, ZipArchiveMode.Read, leaveOpen: false);
        foreach (ZipArchiveEntry entry in archive.Entries) {
            options.CancellationToken.ThrowIfCancellationRequested();
            if (!EpubReader.TryNormalizeArchiveEntryPath(entry.FullName, out string normalized) ||
                !string.Equals(normalized, entry.FullName, StringComparison.Ordinal)) {
                throw new InvalidDataException($"EPUB package contains unsafe or non-canonical entry path '{entry.FullName}'.");
            }
        }
        ZipArchiveEntry[] containers = archive.Entries
            .Where(entry => entry.FullName.Equals("META-INF/container.xml", StringComparison.Ordinal))
            .ToArray();
        if (containers.Length != 1) throw new InvalidDataException("The EPUB package must contain exactly one META-INF/container.xml part.");
        using Stream containerStream = containers[0].Open();
        byte[] containerXml = OfficeProvenanceBinary.ReadBounded(containerStream, options.MaxAssetBytes, options.CancellationToken);
        if (containerXml.LongLength > options.MaxExpandedContainerBytes) {
            throw new OfficeLimitExceededException("provenance", "MaxExpandedContainerBytes", options.MaxExpandedContainerBytes, message: "The EPUB container metadata exceeds the configured expanded-container limit.");
        }
        OfficeProvenanceXml.ValidateMaterializedNodeBudget(containerXml, options, "EPUB container metadata");
        using var xmlInput = new MemoryStream(containerXml, writable: false);
        using XmlReader reader = XmlReader.Create(xmlInput, OfficeProvenanceXml.CreateReaderSettings(options));
        XDocument document = XDocument.Load(reader, LoadOptions.None);
        options.CancellationToken.ThrowIfCancellationRequested();
        XNamespace containerNamespace = "urn:oasis:names:tc:opendocument:xmlns:container";
        if (document.Root?.Name != containerNamespace + "container") {
            throw new InvalidDataException("The EPUB container metadata has an unexpected root element.");
        }
        Dictionary<string, ZipArchiveEntry[]> entriesByPath = archive.Entries
            .GroupBy(entry => entry.FullName, StringComparer.Ordinal)
            .ToDictionary(group => group.Key, group => group.ToArray(), StringComparer.Ordinal);
        XElement[] rootfileContainers = document.Root.Elements(containerNamespace + "rootfiles").ToArray();
        if (rootfileContainers.Length != 1) {
            throw new InvalidDataException("The EPUB container metadata must contain exactly one rootfiles element.");
        }
        int declaredRootfiles = 0;
        bool hasValidPackageDocument = false;
        long expandedMetadataBytes = containerXml.LongLength;
        foreach (XElement rootfile in rootfileContainers[0].Elements(containerNamespace + "rootfile")) {
            options.CancellationToken.ThrowIfCancellationRequested();
            if (++declaredRootfiles > options.MaxContainerEntries) {
                throw new OfficeLimitExceededException("provenance", "MaxContainerEntries", options.MaxContainerEntries, message: "The EPUB container declares too many rootfiles.");
            }
            if (!TryNormalizeRootfilePath((string?)rootfile.Attribute("full-path"), out string path)) {
                throw new InvalidDataException("The EPUB container declares an invalid rootfile path.");
            }
            if (entriesByPath.TryGetValue(path, out ZipArchiveEntry[]? matches)) {
                if (matches.Length != 1) throw new InvalidDataException("The EPUB package contains duplicate declared rootfile entries.");
                if (string.Equals(
                    (string?)rootfile.Attribute("media-type"),
                    "application/oebps-package+xml",
                    StringComparison.OrdinalIgnoreCase) &&
                    TryValidateOpfPackage(matches[0], options, ref expandedMetadataBytes)) {
                    hasValidPackageDocument = true;
                }
            }
        }
        if (declaredRootfiles == 0 || !hasValidPackageDocument) {
            throw new InvalidDataException("The EPUB container must declare at least one bounded OPF package document that exists in the package.");
        }
    }

    private static bool TryValidateOpfPackage(
        ZipArchiveEntry entry,
        OfficeProvenanceOptions options,
        ref long expandedMetadataBytes) {
        long remainingExpandedBytes = options.MaxExpandedContainerBytes - expandedMetadataBytes;
        if (remainingExpandedBytes < 0 || entry.Length > remainingExpandedBytes) {
            throw new OfficeLimitExceededException("provenance", "MaxExpandedContainerBytes", options.MaxExpandedContainerBytes, message: "The EPUB package metadata exceeds the configured expanded-container limit.");
        }
        using Stream source = entry.Open();
        byte[] opf = OfficeProvenanceBinary.ReadBounded(source, Math.Min(options.MaxAssetBytes, remainingExpandedBytes), options.CancellationToken);
        expandedMetadataBytes += opf.LongLength;
        try {
            OfficeProvenanceXml.ValidateMaterializedNodeBudget(opf, options, "EPUB package document");
            using var input = new MemoryStream(opf, writable: false);
            using XmlReader reader = XmlReader.Create(input, OfficeProvenanceXml.CreateReaderSettings(options));
            XDocument document = XDocument.Load(reader, LoadOptions.None);
            options.CancellationToken.ThrowIfCancellationRequested();
            XNamespace opfNamespace = "http://www.idpf.org/2007/opf";
            return document.Root?.Name == opfNamespace + "package";
        } catch (XmlException) {
            return false;
        }
    }

    private static bool TryNormalizeRootfilePath(string? value, out string normalized) {
        normalized = string.Empty;
        if (string.IsNullOrWhiteSpace(value) || value!.IndexOfAny(new[] { '\\', '?', '#' }) >= 0 || value.StartsWith("/", StringComparison.Ordinal)) return false;
        if (HasAbsoluteIriScheme(value)) return false;
        var segments = new List<string>();
        foreach (string encodedSegment in value.Split('/')) {
            if (encodedSegment.Length == 0) return false;
            for (int index = 0; index < encodedSegment.Length; index++) {
                if (encodedSegment[index] != '%') continue;
                if (index > encodedSegment.Length - 3 ||
                    !IsHexDigit(encodedSegment[index + 1]) ||
                    !IsHexDigit(encodedSegment[index + 2])) return false;
                index += 2;
            }
            string segment;
            try { segment = Uri.UnescapeDataString(encodedSegment); }
            catch (UriFormatException) { return false; }
            if (segment.IndexOfAny(new[] { '/', '\\' }) >= 0 || segment.Length == 0) return false;
            if (segment == ".") continue;
            if (segment == "..") {
                if (segments.Count == 0) return false;
                segments.RemoveAt(segments.Count - 1);
                continue;
            }
            segments.Add(segment);
        }
        if (segments.Count == 0) return false;
        normalized = string.Join("/", segments);
        return true;
    }

    private static bool HasAbsoluteIriScheme(string value) {
        int colon = value.IndexOf(':');
        int slash = value.IndexOf('/');
        if (colon <= 0 || slash >= 0 && slash < colon || !IsAsciiLetter(value[0])) return false;
        for (int index = 1; index < colon; index++) {
            char character = value[index];
            if (!IsAsciiLetter(character) && !(character >= '0' && character <= '9') &&
                character != '+' && character != '-' && character != '.') return false;
        }
        return true;
    }

    private static bool IsAsciiLetter(char value) =>
        value is >= 'A' and <= 'Z' or >= 'a' and <= 'z';

    private static bool IsHexDigit(char value) =>
        value is >= '0' and <= '9' or >= 'A' and <= 'F' or >= 'a' and <= 'f';

    private static bool HasPackageSignatures(byte[] data, OfficeProvenanceRemovalOptions options) => OfficeProvenanceZip.HasEntry(
        data,
        path => path.Equals("META-INF/signatures.xml", StringComparison.Ordinal),
        options.Limits.CancellationToken);

    private static OfficeProvenanceSignatureStripResult StripPackageSignatures(byte[] data, OfficeProvenanceRemovalOptions options) {
        return OfficeProvenanceZip.RemoveEntries(
            data,
            path => path.Equals("META-INF/signatures.xml", StringComparison.Ordinal),
            options.Limits.MaxExpandedContainerBytes,
            maximumOutputBytes: options.EffectiveMaxOutputBytes,
            cancellationToken: options.Limits.CancellationToken);
    }
}
