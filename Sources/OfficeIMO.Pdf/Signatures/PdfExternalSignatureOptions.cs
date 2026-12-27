namespace OfficeIMO.Pdf;

/// <summary>Options for preparing a dependency-free external PDF signature placeholder.</summary>
[PowerForge.Fluent.Fluent]
public sealed class PdfExternalSignatureOptions : IPdfOperationCancellation {
    /// <summary>Default maximum PDF source size accepted by one-shot signing APIs (512 MiB).</summary>
    public static long DefaultMaxInputBytes => 512L * 1024L * 1024L;
    internal const int MaximumReservedSignatureContentsBytes = 1024 * 1024;

    private string _fieldName = "Signature1";
    private int _reservedSignatureContentsBytes = 32768;

    /// <summary>Maximum PDF source bytes accepted before signature preparation begins.</summary>
    public long MaxInputBytes { get; set; } = DefaultMaxInputBytes;

    /// <summary>Maximum prepared PDF bytes. The default matches the limit used to complete a persisted signature (768 MiB).</summary>
    public long MaxPreparedOutputBytes { get; set; } = DefaultMaxInputBytes + 256L * 1024L * 1024L;

    // Operation cancellation; public methods take it as a parameter and bind it to a per-call copy.
    System.Threading.CancellationToken IPdfOperationCancellation.CancellationToken { get => CancellationToken; set => CancellationToken = value; }

    internal System.Threading.CancellationToken CancellationToken { get; set; }

    object IPdfOperationCancellation.CloneForOperation() => MemberwiseClone();

    /// <summary>High-level signature intent. Approval is the default.</summary>
    public PdfSignatureProfile Profile { get; set; } = PdfSignatureProfile.Approval;

    /// <summary>DocMDP permission emitted for certification signatures.</summary>
    public PdfCertificationPermissionLevel CertificationPermission { get; set; } = PdfCertificationPermissionLevel.NoChanges;

    /// <summary>Optional visible widget and appearance-stream settings. A field that is already on a page keeps its page, position and size.</summary>
    public PdfVisibleSignatureAppearanceOptions? VisibleAppearance { get; set; }

    /// <summary>
    /// Name of the signature field. An unsigned signature field of this name is filled, with its lock and seed value entries applied;
    /// otherwise a field is added. A name that belongs to a signed field or another kind of field is refused.
    /// </summary>
    public string FieldName {
        get => _fieldName;
        set {
            ArgumentException.ThrowIfNullOrWhiteSpace(value);

            _fieldName = value;
        }
    }

    /// <summary>Signature handler filter. The default is Adobe.PPKLite.</summary>
    public string Filter { get; set; } = "Adobe.PPKLite";

    /// <summary>Signature subfilter describing the external signature bytes that will be injected later.</summary>
    public PdfExternalSignatureSubFilter SubFilter { get; set; } = PdfExternalSignatureSubFilter.DetachedCms;

    /// <summary>Display name of the signer, emitted as /Name when supplied.</summary>
    public string? Name { get; set; }

    /// <summary>Signing reason, emitted as /Reason when supplied.</summary>
    public string? Reason { get; set; }

    /// <summary>Signing location, emitted as /Location when supplied.</summary>
    public string? Location { get; set; }

    /// <summary>Signer contact information, emitted as /ContactInfo when supplied.</summary>
    public string? ContactInfo { get; set; }

    /// <summary>Signing timestamp metadata. Defaults to the current UTC timestamp when omitted.</summary>
    public DateTimeOffset? SigningTime { get; set; }

    /// <summary>Number of raw signature bytes to reserve inside /Contents before hex encoding.</summary>
    public int ReservedSignatureContentsBytes {
        get => _reservedSignatureContentsBytes;
        set {
            if (value < 256) {
                throw new ArgumentOutOfRangeException(nameof(value), "Reserve at least 256 signature bytes.");
            }

            if (value > MaximumReservedSignatureContentsBytes) {
                throw new ArgumentOutOfRangeException(nameof(value), "Reserved signature contents cannot exceed 1 MB.");
            }

            _reservedSignatureContentsBytes = value;
        }
    }
}
