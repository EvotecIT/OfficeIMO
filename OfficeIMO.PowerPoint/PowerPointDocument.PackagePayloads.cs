using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;

namespace OfficeIMO.PowerPoint;

public sealed partial class PowerPointDocument {
    /// <summary>Gets inert embedded package, OLE and ActiveX descriptors from the loaded presentation.</summary>
    public IReadOnlyList<OfficeEmbeddedPayloadInfo> GetEmbeddedPayloads(bool includeSha256 = false) {
        ThrowIfDisposed();
        if (GetPackagePayloads(default) is { } payloads) {
            return payloads.Select(info => ReadPackagePayloadInfo(info, includeSha256)).ToArray();
        }
        using var snapshot = new MemoryStream(CapturePackageBytes(), writable: false);
        using OfficeOpcEditablePackage package = OfficeOpcEditablePackage.Open(snapshot);
        AssembleSnapshotPieces(package);
        payloads = CollectPackagePayloads(visit => TryVisitPackageGraph(package, CancellationToken.None, visit))
            ?? throw new InvalidDataException("The presentation has invalid package relationships.");
        return payloads.Select(info => {
            using Stream content = package.OpenPartContentStream(info.PartUri, CancellationToken.None);
            return ReadPayloadContent(info, content, includeSha256);
        }).ToArray();
    }

    private static void AssembleSnapshotPieces(OfficeOpcEditablePackage package) {
        string[] pieces = package.PartNames.Where(OfficeOpcPieceAssembler.HasPieceSuffix).ToArray();
        if (pieces.Length == 0) return;
        var policy = new OfficePackageSecurityOptions();
        long remaining = policy.MaxTotalUncompressedBytes;
        var physical = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
        foreach (string piece in pieces) {
            if (!package.TryGetStoredLength(piece, out long length) || length > Math.Min(remaining, policy.MaxPartUncompressedBytes)) {
                throw new InvalidDataException("Interleaved presentation content exceeds the package size limit.");
            }
            physical.Add(piece, package.ReadPartBytes(piece));
            remaining -= length;
        }
        Dictionary<string, byte[]> logical = OfficeOpcPieceAssembler.Assemble(physical, checked((int)policy.MaxPartUncompressedBytes), default);
        foreach (var part in logical) {
            package.CreateBinaryPart(part.Key, null, part.Value);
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
        using LegacyPptPackageView package = LegacyPptPackageView.Inspect(this);
        LegacyPptPartView part = package.Presentation.RelatedPart(VbaProjectRelationshipType);
        if (part.IsNone || !part.HasContentType(VbaProjectContentType)) return null;
        bool signed = part.Relationships.Any(edge => !edge.TargetPart.IsNone &&
            IsVbaProjectSignature(edge.Type, edge.TargetPart.ContentType ?? string.Empty));
        return new PackageVbaProject(part.Name, signed).Describe(part.ReadBytes(maxBytes), includeSha256);
    }
}
