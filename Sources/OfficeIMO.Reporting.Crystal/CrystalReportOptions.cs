namespace OfficeIMO.Reporting.Crystal;

/// <summary>Options for reading native Crystal report content.</summary>
public sealed class CrystalReportOptions {
    private byte[]? _formatKey;

    /// <summary>Gets or sets the import budgets. Null uses the default legacy import limits.</summary>
    public OfficeLegacyImportLimits? Limits { get; set; }

    /// <summary>Gets or sets the default print margin in twentieths of a point when no margin is stored.</summary>
    public int DefaultMarginTwips { get; set; } = 200;

    /// <summary>Gets or sets the fallback paper size in twentieths of a point for reports that depend on the printer.</summary>
    public (int Width, int Height)? DefaultPaperTwips { get; set; }

    /// <summary>Allows portable printer fonts. The output loss policy still applies to substitutions.</summary>
    public bool UsePortablePrinterFonts { get; set; }

    internal void Validate() {
        ArgumentOutOfRangeException.ThrowIfLessThan(DefaultMarginTwips, 0);
        if (DefaultPaperTwips is { Width: <= 0 } or { Height: <= 0 }) {
            throw new ArgumentOutOfRangeException(nameof(DefaultPaperTwips));
        }
    }

    /// <summary>Gets or sets the 16-byte format key used to read encrypted definitions and saved data.</summary>
    /// <remarks>
    /// No key is built in. Without one, encrypted content is refused with <c>CRYSTAL_FORMAT_KEY_REQUIRED</c> and estate
    /// inspection reports the file as blocked. The value is copied on assignment and on read.
    /// </remarks>
    /// <exception cref="ArgumentException">The key is not exactly 16 bytes long.</exception>
    public byte[]? FormatKey {
        get => _formatKey is null ? null : (byte[])_formatKey.Clone();
        set {
            if (value is not null && value.Length != CrystalDefinitionPayload.BlockLength) {
                throw new ArgumentException("The Crystal format key must be exactly 16 bytes long.", nameof(value));
            }
            _formatKey = value is null ? null : (byte[])value.Clone();
        }
    }
}
