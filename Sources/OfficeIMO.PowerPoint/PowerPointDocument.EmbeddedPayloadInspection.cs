using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.PowerPoint;

public sealed partial class PowerPointDocument {
    /// <summary>Inventories the VBA part and signature relationship without reading its bytes or decoding module names. Payload length remains unknown.</summary>
    public OfficeVbaProjectInfo? InspectVbaProjectMetadata() {
        ThrowIfDisposed();
        if (TryReadPackageVbaProject(maximumBytes: null, inspectSignature: true, out var project, out _)) return project?.Describe();
        return InspectPackageVbaSnapshot(maximumBytes: null, includeSha256: false);
    }

    /// <summary>Inventories inert native payloads and creates a bounded cumulative read session. Keep this presentation open for new reads; returned streams are detached and caller-owned.</summary>
    public OfficeEmbeddedPayloadInspection InspectEmbeddedPayloads(OfficeEmbeddedPayloadInspectionOptions? options = null, CancellationToken cancellationToken = default) {
        ThrowIfDisposed();
        return new OfficeEmbeddedPayloadInspection(PackagePayloadSources(cancellationToken), options, cancellationToken);
    }

    /// <summary>Inventories payloads within explicit count/member/aggregate/work ceilings without scanning unrequested bytes unless hashing is requested.</summary>
    public IReadOnlyList<OfficeEmbeddedPayloadInfo> GetEmbeddedPayloads(OfficeEmbeddedPayloadInspectionOptions options, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(options);
        using OfficeEmbeddedPayloadInspection inspection = InspectEmbeddedPayloads(options, cancellationToken);
        return inspection.Payloads;
    }

    /// <summary>Opens a complete bounded read-only detached payload stream. The caller owns its lifetime; no external target is accessed.</summary>
    public Stream OpenEmbeddedPayload(string id, long maximumBytes, CancellationToken cancellationToken = default) {
        ThrowIfDisposed();
        ArgumentOutOfRangeException.ThrowIfNegative(maximumBytes);
        cancellationToken.ThrowIfCancellationRequested();
        ArgumentException.ThrowIfNullOrWhiteSpace(id);
        OfficeEmbeddedPayloadSource source = PackagePayloadSources(cancellationToken)
            .FirstOrDefault(candidate => string.Equals(candidate.Info.Id, id, StringComparison.Ordinal))
            ?? throw new KeyNotFoundException($"Embedded package payload '{id}' was not found.");
        using var inspection = new OfficeEmbeddedPayloadInspection(new[] { source },
            new OfficeEmbeddedPayloadInspectionOptions {
                MaxPayloads = 1, MaxPayloadBytes = maximumBytes, MaxTotalPayloadBytes = maximumBytes, MaxReadBytes = maximumBytes
            }, cancellationToken);
        return inspection.OpenRead(0, cancellationToken);
    }

    private IEnumerable<OfficeEmbeddedPayloadSource> PackagePayloadSources(CancellationToken cancellationToken) {
        if (GetPackagePayloads(cancellationToken) is { } payloads) return payloads.Select(CreatePackagePayloadSource);

        byte[] bytes = CapturePackageBytes();
        using OfficeOpcEditablePackage package = OpenPayloadSnapshot(bytes, cancellationToken);
        payloads = CollectSnapshotPayloads(package, cancellationToken);

        // The inspection serializes its reads. Each operation owns the temporary package and the callback opens
        // its content stream while that package is live, even when the payload is hashed during construction.
        OfficeOpcEditablePackage? opened = null;
        return payloads.Select(info => new OfficeEmbeddedPayloadSource(info,
            token => opened!.OpenPartContentStream(info.PartUri, token),
            executeCancelableRead: (read, token) => {
                ThrowIfDisposed();
                using OfficeOpcEditablePackage snapshot = OpenPayloadSnapshot(bytes, token);
                opened = snapshot;
                try { read(); }
                finally { opened = null; }
            }));
    }
}
