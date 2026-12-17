namespace OfficeIMO.Rtf;

/// <summary>
/// Embedded font metadata stored inside a font table entry.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed partial class RtfFontEmbedding {
    /// <summary>Embedded font type.</summary>
    public RtfEmbeddedFontType Type { get; set; }

    /// <summary>Optional file name from the <c>{\*\fontfile ...}</c> destination.</summary>
    public string? FileName { get; set; }

    /// <summary>Optional file name code page from <c>\cpg</c> inside <c>\fontfile</c>.</summary>
    public int? FileCodePage { get; set; }

    /// <summary>Embedded font payload length in bytes.</summary>
    public long Length => Data.LongLength;

    /// <summary>Returns a copy of the embedded font payload.</summary>
    public byte[] ToBytes() => (byte[])Data.Clone();

    /// <summary>Opens a read-only stream over the embedded font payload.</summary>
    public Stream OpenRead() => new MemoryStream(Data, writable: false);

    /// <summary>Replaces the embedded font payload with a copy of the given bytes.</summary>
    /// <param name="data">The new payload. An empty array removes it.</param>
    /// <returns>The same font embedding.</returns>
    public RtfFontEmbedding ReplaceData(byte[] data) {
        ArgumentNullException.ThrowIfNull(data);
        Data = (byte[])data.Clone();
        return this;
    }

    internal byte[] Data { get; set; } = Array.Empty<byte>();
}
