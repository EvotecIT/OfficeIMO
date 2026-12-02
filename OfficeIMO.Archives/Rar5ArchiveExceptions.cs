namespace OfficeIMO.Archives;

/// <summary>A selected RAR5 entry uses compression outside the supported reader profile.</summary>
public sealed class Rar5CompressionNotSupportedException : NotSupportedException {
    internal Rar5CompressionNotSupportedException(string entryName, int method, long dictionarySize, string reason)
        : base(FormattableString.Invariant($"RAR 5 entry '{entryName}' uses compression method {method} and a {dictionarySize}-byte dictionary. {reason}")) {
        EntryName = entryName;
        Method = method;
        DictionarySize = dictionarySize;
    }

    /// <summary>Authored archive entry name.</summary>
    public string EntryName { get; }
    /// <summary>Compression method from the RAR5 file header.</summary>
    public int Method { get; }
    /// <summary>Dictionary size in bytes declared by the file header.</summary>
    public long DictionarySize { get; }
}

/// <summary>A RAR5 encryption record or containing archive falls outside the supported reader profile.</summary>
public sealed class Rar5EncryptionNotSupportedException : NotSupportedException {
    internal Rar5EncryptionNotSupportedException(long byteOffset, string? entryName, string reason)
        : base((entryName is null
            ? FormattableString.Invariant($"Unsupported RAR5 header encryption at byte offset {byteOffset}.")
            : FormattableString.Invariant($"Unsupported RAR5 encryption for '{entryName}' at byte offset {byteOffset}.")) + " " + reason) {
        ByteOffset = byteOffset;
        EntryName = entryName;
    }

    /// <summary>Offset of the encryption declaration in its volume.</summary>
    public long ByteOffset { get; }
    /// <summary>Encrypted member name, or null for archive-header encryption.</summary>
    public string? EntryName { get; }
}
