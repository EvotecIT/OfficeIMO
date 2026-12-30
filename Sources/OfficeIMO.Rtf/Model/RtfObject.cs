namespace OfficeIMO.Rtf;

/// <summary>
/// Dependency-free representation of an RTF embedded or linked object.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed partial class RtfObject : IRtfInline, IRtfBlock {
    private byte[]? _data;
    private RtfPayloadSource? _deferredPayload;
    /// <summary>Creates an RTF object with optional raw object payload.</summary>
    public RtfObject(RtfObjectKind kind = RtfObjectKind.Unknown, byte[]? data = null) {
        Kind = kind;
        Data = data ?? Array.Empty<byte>();
    }

    /// <summary>Object embedding or linking kind.</summary>
    public RtfObjectKind Kind { get; set; }

    /// <summary>Object class text from <c>\objclass</c> when present.</summary>
    public string? ClassName { get; set; }

    /// <summary>Object name text from <c>\objname</c> when present.</summary>
    public string? Name { get; set; }

    /// <summary>Whether a tracked change deleted the object when it was read. The runs of the result carry their own state.</summary>
    internal bool IsDeleted { get; set; }

    /// <summary>Returns a copy of the raw bytes from the <c>\objdata</c> destination.</summary>
    public byte[] ToBytes() => (byte[])Data.Clone();

    /// <summary>Opens a read-only stream over the raw bytes from the <c>\objdata</c> destination.</summary>
    public Stream OpenRead() => new MemoryStream(Data, writable: false);

    /// <summary>Replaces the raw object payload with a copy of the given bytes.</summary>
    /// <param name="data">The new payload. An empty array removes it.</param>
    /// <returns>The same object.</returns>
    public RtfObject ReplaceData(byte[] data) {
        ArgumentNullException.ThrowIfNull(data);
        Data = (byte[])data.Clone();
        return this;
    }

    internal byte[] Data {
        get { if (_data == null) { _data = _deferredPayload!.ReadBytes(); _deferredPayload = null; } return _data; }
        set { _data = value; _deferredPayload = null; }
    }
    /// <summary>Available decoded byte length without materializing a deferred source payload.</summary>
    public long Length => _data?.LongLength ?? _deferredPayload!.ActualLength;
    internal void SetDeferredPayload(RtfPayloadSource source) { _data = null; _deferredPayload = source; }

    /// <summary>Object source width in twips or object units when declared by <c>\objw</c>.</summary>
    public OfficeLength? Width { get; set; }

    /// <summary>Object source height in twips or object units when declared by <c>\objh</c>.</summary>
    public OfficeLength? Height { get; set; }

    /// <summary>Horizontal scale percentage when declared by <c>\objscalex</c>.</summary>
    public int? ScaleX { get; set; }

    /// <summary>Vertical scale percentage when declared by <c>\objscaley</c>.</summary>
    public int? ScaleY { get; set; }

    /// <summary>Textual/rich fallback result shown by readers that cannot activate the object.</summary>
    public RtfParagraph Result { get; private set; } = new RtfParagraph();

    /// <summary>Picture fallback result when the object declares a result picture.</summary>
    public RtfImage? ResultImage { get; set; }

    /// <summary>Returns the fallback result as plain text.</summary>
    public string ToPlainText() => Result.ToPlainText();
}
