using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

public partial class WordDocument {
    /// <summary>Inventories the VBA part and signature relationship without reading its bytes or decoding module names. Payload length remains unknown.</summary>
    public OfficeVbaProjectInfo? InspectVbaProjectMetadata() => GetVbaPart(out _) is { } part
        ? new OfficeVbaProjectInfo(part.PartName, part.ContentType!, -1, null, Array.Empty<string>(),
            VbaSignatureRelationships(part).Any(), moduleInspectionRequested: false)
        : null;

    /// <summary>Inventories inert native payloads and creates a bounded cumulative read session. Keep this document open for new reads; returned streams are detached and caller-owned.</summary>
    public OfficeEmbeddedPayloadInspection InspectEmbeddedPayloads(OfficeEmbeddedPayloadInspectionOptions? options = null, CancellationToken cancellationToken = default) {
        if (_ownedModel is { } model) {
            return new OfficeEmbeddedPayloadInspection(FindOwnedPayloads(model).Select(payload => CreateOwnedPayloadSource(model, payload)),
                options, cancellationToken);
        }
        return OfficeOpenXmlPackagePayload.Inspect(_wordprocessingDocument, options, cancellationToken);
    }

    /// <summary>Inventories payloads within explicit count/member/aggregate/work ceilings without scanning unrequested bytes unless hashing is requested.</summary>
    public IReadOnlyList<OfficeEmbeddedPayloadInfo> GetEmbeddedPayloads(OfficeEmbeddedPayloadInspectionOptions options, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(options);
        using OfficeEmbeddedPayloadInspection inspection = InspectEmbeddedPayloads(options, cancellationToken);
        return inspection.Payloads;
    }

    /// <summary>Opens a complete bounded read-only detached payload stream. The caller owns its lifetime; no external target is accessed.</summary>
    public Stream OpenEmbeddedPayload(string id, long maximumBytes, CancellationToken cancellationToken = default) {
        if (_ownedModel is not { } model) return OfficeOpenXmlPackagePayload.OpenDetached(_wordprocessingDocument, id, maximumBytes, cancellationToken);
        ArgumentOutOfRangeException.ThrowIfNegative(maximumBytes);
        cancellationToken.ThrowIfCancellationRequested();
        OwnedPayload payload = FindOwnedPayload(model, id);
        using var inspection = new OfficeEmbeddedPayloadInspection(new[] { CreateOwnedPayloadSource(model, payload) },
            new OfficeEmbeddedPayloadInspectionOptions {
                MaxPayloads = 1, MaxPayloadBytes = maximumBytes, MaxTotalPayloadBytes = maximumBytes, MaxReadBytes = maximumBytes
            }, cancellationToken);
        return inspection.OpenRead(0, cancellationToken);
    }

    // The length stays unknown, as it does for a part the inventory has not read, so listing payloads reads none of them.
    private static OfficeEmbeddedPayloadSource CreateOwnedPayloadSource(WordPackageModel model, OwnedPayload payload) {
        var info = new OfficeEmbeddedPayloadInfo(payload.Id, payload.Kind, payload.OwnerPartUri, payload.RelationshipId,
            payload.PartName, model.Package.GetContentType(payload.PartName) ?? string.Empty,
            Path.GetFileName(payload.PartName.Replace('/', Path.DirectorySeparatorChar)), -1, sha256: null);
        return new OfficeEmbeddedPayloadSource(info, token => {
            token.ThrowIfCancellationRequested();
            return model.Package.OpenPartRead(payload.PartName);
        });
    }
}
