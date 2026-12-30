namespace OfficeIMO.OpenDocument;

/// <summary>Controls bounded package and XML loading.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OdfLoadOptions {
    /// <summary>Receives the report once when a load completes, including when there are no diagnostics.</summary>
    public Action<OfficeConversionReport>? OnReport { get; set; }

    /// <summary>Defers unencrypted non-XML package payload expansion until native byte access or save. Default: false.</summary>
    /// <remarks>The document owns a bounded immutable compressed snapshot. XML/control entries are read eagerly.
    /// Encrypted non-XML entries are unsupported in this profile and refused before key derivation or binary allocation;
    /// encrypted XML retains ordinary decryption and integrity checks without retaining a password or key.
    /// Flat XML with inline office:binary-data is unsupported in this profile and refused before Base64 decoding.</remarks>
    public bool DeferBinaryPayloads { get; set; }
    /// <summary>Password used to decrypt an encrypted package.</summary>
    /// <remarks>
    /// The password is used only while loading and is not retained by the document. A password must be supplied
    /// again when an encrypted document is saved with encryption.
    /// </remarks>
    public string? Password { get; set; }

    /// <summary>Maximum input size in bytes: the package, flat XML file or stream.</summary>
    public long MaxInputBytes { get; set; } = 512L * 1024L * 1024L;

    /// <summary>Maximum number of ZIP entries.</summary>
    public int MaxEntries { get; set; } = 10000;

    /// <summary>Maximum uncompressed size of one entry.</summary>
    /// <remarks>Unless it is set, the limit is 128 MiB or 50 times the size of the input, whichever is larger.</remarks>
    public long MaxEntryUncompressedBytes { get => _maxEntryUncompressedBytes ?? Math.Max(DefaultEntryBytes, _expandedBytes); set => _maxEntryUncompressedBytes = value; }

    /// <summary>Maximum aggregate uncompressed package size.</summary>
    /// <remarks>Unless it is set, the limit is 512 MiB or 50 times the size of the input, whichever is larger.</remarks>
    public long MaxTotalUncompressedBytes { get => _maxTotalUncompressedBytes ?? Math.Max(DefaultTotalBytes, _expandedBytes); set => _maxTotalUncompressedBytes = value; }

    /// <summary>Maximum aggregate PBKDF2 iterations across all encrypted entries.</summary>
    /// <remarks>The default is 10,000,000 iterations. The complete manifest is preflighted before any key derivation.</remarks>
    public long MaxTotalKdfIterations { get; set; } = 10_000_000L;

    /// <summary>Maximum declared expansion ratio for a compressed entry.</summary>
    public double MaxCompressionRatio { get; set; } = 300d;

    /// <summary>Maximum archive path depth.</summary>
    public int MaxDepth { get; set; } = 32;

    /// <summary>Maximum characters allowed in one parsed XML part.</summary>
    /// <remarks>Unless it is set, the limit is 64 Mi characters or 50 times the size of the input in bytes, whichever is larger.</remarks>
    public long MaxXmlCharacters { get => _maxXmlCharacters ?? Math.Max(DefaultXmlCharacters, _expandedBytes); set => _maxXmlCharacters = value; }

    /// <summary>Maximum element nesting depth allowed in one parsed XML part.</summary>
    public int MaxXmlDepth { get; set; } = 256;

    // Spreadsheets expand most, usually 10 to 30 times.
    private const long OrdinaryExpansion = 50L;
    private const long DefaultEntryBytes = 128L * 1024L * 1024L;
    private const long DefaultTotalBytes = 512L * 1024L * 1024L;
    private const long DefaultXmlCharacters = 64L * 1024L * 1024L;
    private long? _maxEntryUncompressedBytes;
    private long? _maxTotalUncompressedBytes;
    private long? _maxXmlCharacters;

    private long _expandedBytes;

    /// <summary>Raises the limits the caller left unset to what an input of this many bytes holds.</summary>
    internal void ScaleTo(long inputBytes) => _expandedBytes = Math.Max(_expandedBytes, inputBytes * OrdinaryExpansion);

    internal OdfLoadOptions Normalize() {
        return new OdfLoadOptions {
            _expandedBytes = _expandedBytes,
            DeferBinaryPayloads = DeferBinaryPayloads,
            Password = Password,
            MaxInputBytes = Math.Max(1L, MaxInputBytes),
            MaxEntries = Math.Max(1, MaxEntries),
            _maxEntryUncompressedBytes = _maxEntryUncompressedBytes is long entryUncompressedBytes ? Math.Max(1L, entryUncompressedBytes) : null,
            _maxTotalUncompressedBytes = _maxTotalUncompressedBytes is long totalUncompressedBytes ? Math.Max(1L, totalUncompressedBytes) : null,
            MaxTotalKdfIterations = Math.Max(1L, MaxTotalKdfIterations),
            MaxCompressionRatio = MaxCompressionRatio <= 0d ? 1d : MaxCompressionRatio,
            MaxDepth = Math.Max(1, MaxDepth),
            _maxXmlCharacters = _maxXmlCharacters is long xmlCharacters ? Math.Max(1L, xmlCharacters) : null,
            MaxXmlDepth = Math.Max(1, MaxXmlDepth)
        };
    }
}
