namespace OfficeIMO.Epub;

/// <summary>Manifest resource discovered in an EPUB package.</summary>
public sealed class EpubResource {
    internal EpubResource() { }

    private byte[]? _data;

    /// <summary>OPF manifest item identifier.</summary>
    public string Id { get; internal set; } = string.Empty;

    /// <summary>Normalized archive path or external URL.</summary>
    public string Path { get; internal set; } = string.Empty;

    /// <summary>Original manifest href.</summary>
    public string? Href { get; internal set; }

    /// <summary>Whether this manifest item references an external resource.</summary>
    public bool IsRemote { get; internal set; }

    /// <summary>External URL, including a scheme-relative URL, when <see cref="IsRemote"/> is true.</summary>
    public string? RemoteUri { get; internal set; }

    /// <summary>Declared media type.</summary>
    public string? MediaType { get; internal set; }

    /// <summary>Space-separated OPF properties.</summary>
    public string? Properties { get; internal set; }

    /// <summary>Uncompressed resource length.</summary>
    public long LengthBytes { get; internal set; }

    /// <summary>Encryption declaration for this resource, when present.</summary>
    public EpubEncryptionInfo? Encryption { get; internal set; }

    /// <summary>Whether recognized EPUB font obfuscation was removed from <see cref="Bytes"/>.</summary>
    public bool WasDeobfuscated { get; internal set; }

    /// <summary>A copy of the resource payload, or null when the caller did not request it.</summary>
    public byte[]? Bytes {
        get => _data == null ? null : (byte[])_data.Clone();
        internal set => _data = value == null ? null : (byte[])value.Clone();
    }
}
