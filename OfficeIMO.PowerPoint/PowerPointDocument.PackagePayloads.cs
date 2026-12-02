using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.PowerPoint;

public sealed partial class PowerPointDocument {
    /// <summary>Gets inert embedded package, OLE and ActiveX descriptors from the loaded presentation.</summary>
    public IReadOnlyList<OfficeEmbeddedPayloadInfo> GetEmbeddedPayloads(bool includeSha256 = false) {
        ThrowIfDisposed();
        if (GetPackagePayloads(default) is { } payloads) {
            return payloads.Select(info => ReadPackagePayloadInfo(info, includeSha256)).ToArray();
        }
        using OfficeOpcEditablePackage package = OpenPayloadSnapshot(CapturePackageBytes(), default);
        payloads = CollectSnapshotPayloads(package, default);
        return payloads.Select(info => {
            using Stream content = package.OpenPartContentStream(info.PartUri, CancellationToken.None);
            return ReadPayloadContent(info, content, includeSha256);
        }).ToArray();
    }

    private static List<OfficeEmbeddedPayloadInfo> CollectSnapshotPayloads(OfficeOpcEditablePackage package, CancellationToken cancellationToken) =>
        CollectPackagePayloads(visit => TryVisitPackageGraph(package, cancellationToken, visit))
        ?? throw new InvalidDataException("The presentation has invalid package relationships.");

    private static OfficeOpcEditablePackage OpenPayloadSnapshot(byte[] bytes, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        OfficeOpcEditablePackage package = OfficeOpcEditablePackage.Open(new MemoryStream(bytes, writable: false));
        try {
            AssemblePackagePieces(package, cancellationToken);
            return package;
        } catch {
            package.Dispose();
            throw;
        }
    }

    private static void AssemblePackagePieces(OfficeOpcEditablePackage package, CancellationToken cancellationToken,
        HashSet<string>? assembledRelationships = null) {
        string[] pieces = package.PartNames.Where(OfficeOpcPieceAssembler.HasPieceSuffix).ToArray();
        if (pieces.Length == 0) return;
        var policy = new OfficePackageSecurityOptions();
        long remaining = policy.MaxTotalUncompressedBytes;
        var physical = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
        foreach (string piece in pieces) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!package.TryGetStoredLength(piece, out long length) || length > Math.Min(remaining, policy.MaxPartUncompressedBytes)) {
                throw new InvalidDataException("Interleaved presentation content exceeds the package size limit.");
            }
            physical.Add(piece, package.ReadPartBytes(piece));
            remaining -= length;
        }
        Dictionary<string, byte[]> logical = OfficeOpcPieceAssembler.Assemble(physical, checked((int)policy.MaxPartUncompressedBytes), cancellationToken);
        foreach (string name in logical.Keys) {
            if (package.PartExists(name)) throw new InvalidDataException("OPC part has both atomic and interleaved storage.");
        }
        foreach (var part in logical) {
            package.CreateBinaryPart(part.Key, null, part.Value);
            if (assembledRelationships != null && OfficeOpcPartNames.GetRelationshipSourceDirectory(part.Key) != null)
                assembledRelationships.Add(PartIdentity(part.Key));
        }
        foreach (string piece in pieces) package.DeletePart(piece);
    }

    /// <summary>Inspects attached VBA metadata without executing code, within an explicit decoded-size limit.</summary>
    public OfficeVbaProjectInfo? InspectVbaProject(bool includeSha256 = false, long maxBytes = OfficeVbaProjectInfo.DefaultMaximumProjectBytes) {
        ThrowIfDisposed();
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxBytes);
        if (TryReadPackageVbaProject(maxBytes, inspectSignature: true, out var project, out byte[]? bytes)) {
            return project?.Describe(bytes, includeSha256);
        }
        return InspectPackageVbaSnapshot(maxBytes, includeSha256);
    }

    private OfficeVbaProjectInfo? InspectPackageVbaSnapshot(long? maximumBytes, bool includeSha256) =>
        ReadPackageVbaSnapshot(maximumBytes, inspectSignature: true, out byte[]? bytes)?.Describe(bytes, includeSha256);

    private PackageVbaProject? ReadPackageVbaSnapshot(long? maximumBytes, bool inspectSignature, out byte[]? bytes) {
        bytes = null;
        using OfficeOpcEditablePackage package = OpenPayloadSnapshot(CapturePackageBytes(), default);
        try {
            if (!TryVisitPackageGraph(package, default, static _ => { }, validateForSave: true, allowUnknownPartTypes: true)) {
                throw new InvalidDataException("The presentation has invalid package relationships.");
            }
        } catch (System.Xml.XmlException exception) {
            throw new InvalidDataException("The presentation has invalid package relationships.", exception);
        }
        string? main = FirstRelated(package, null, OfficeOpcPackage.OfficeDocumentRelationshipType, out _);
        string? part = main == null ? null : FirstRelated(package, main, VbaProjectRelationshipType, out _);
        if (part == null || !string.Equals(package.GetContentType(part), VbaProjectContentType, StringComparison.OrdinalIgnoreCase)) return null;
        bool signed = inspectSignature && ReadEditablePackageRelationships(package, part)?.Any(edge =>
            !edge.IsExternal && edge.TargetPartName is { } target && package.PartExists(target) &&
            IsVbaProjectSignature(edge.Type, package.GetContentType(target) ?? string.Empty)) == true;
        if (maximumBytes.HasValue) {
            if (package.TryGetBinaryLength(part, out long length)) OfficeStreamReader.EnsureWithinLimit(length, maximumBytes);
            using Stream content = package.OpenPartContentStream(part, default);
            bytes = OfficeStreamReader.ReadAllBytes(content, maximumBytes);
        }
        return new PackageVbaProject(part, signed);
    }
}
