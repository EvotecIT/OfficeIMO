namespace OfficeIMO.Archives;

/// <summary>A legacy RAR4 signature was found. The managed reader supports RAR5.</summary>
public sealed class Rar4ArchiveNotSupportedException : NotSupportedException {
    /// <summary>Creates an unsupported format error at the legacy signature offset.</summary>
    public Rar4ArchiveNotSupportedException(long byteOffset)
        : base(FormattableString.Invariant($"RAR 4 not supported (signature at byte offset {byteOffset}). This reader accepts RAR 5.")) {
        ByteOffset = byteOffset;
    }

    /// <summary>The zero-based offset of the legacy signature.</summary>
    public long ByteOffset { get; }
}
