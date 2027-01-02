using OfficeIMO.Drawing;
using OfficeIMO.Legacy;

namespace OfficeIMO.Reporting.Crystal;

/// <summary>Settings for loading Crystal Reports files.</summary>
[PowerForge.Fluent.Fluent]
public sealed class CrystalReportLoadOptions {
    /// <summary>Receives the report once when a load completes, including when there are no diagnostics.</summary>
    public Action<OfficeConversionReport>? OnReport { get; set; }

    private byte[]? _formatKey;

    /// <summary>New settings with lower limits for files from outside sources. Change them freely.</summary>
    public static CrystalReportLoadOptions UntrustedDefaults => new() {
        MaxInputBytes = 16 * 1024 * 1024,
        Limits = new LegacyImportLimits {
            MaxTextCharacters = 1024 * 1024,
            MaxRecords = 250_000,
            MaxItems = 50_000,
            MaxCompoundStreams = 256,
            MaxResourceBytes = 32 * 1024 * 1024,
            MaxImagePixels = 8 * 1024 * 1024
        }
    };

    /// <summary>Gets or sets the 16-byte key that decrypts encrypted report content.</summary>
    /// <remarks>
    /// Crystal Reports encrypts saved data, and often the report definition too, with a key that belongs to the file format.
    /// It is not a password chosen by the report's author. OfficeIMO does not include that key, so your application
    /// supplies it. Without it, encrypted reports and saved data fail with <c>CRYSTAL_FORMAT_KEY_REQUIRED</c>, and an
    /// inventory lists them as blocked. The value is copied on assignment and on read, and never appears in messages.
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

    /// <summary>Gets or sets whether the report uses the rows saved in the file instead of rows you supply. Needs <see cref="FormatKey"/>.</summary>
    public bool UseSavedData { get; set; }

    /// <summary>Expand supported on-demand subreports as ordinary static content during page output.</summary>
    /// <remarks>Off by default. Page output can request each expanded child's data from the host.
    /// Reading the definition or exporting only the parent table never evaluates the child.</remarks>
    public bool ExpandOnDemandSubreports { get; set; }

    /// <summary>Gets or sets the maximum report file size in bytes. The default is 64 MiB; values above 2 GiB are capped there.</summary>
    public long MaxInputBytes { get; set; } = LegacyImportLimits.DefaultMaxInputBytes;

    /// <summary>Gets or sets the size limits for the report content. Null uses the defaults.</summary>
    public LegacyImportLimits? Limits { get; set; }

    /// <summary>Gets or sets the page margin for reports that store none. Defaults to 10 points.</summary>
    public OfficeLength DefaultMargin { get; set; } = OfficeLength.Points(10);

    /// <summary>Gets or sets the paper size for reports that take it from the printer. Null reports the missing size when exporting pages.</summary>
    public OfficePageSize? DefaultPaperSize { get; set; }

    /// <summary>Gets or sets whether fonts built into a printer may be replaced with similar ones. Each replacement is reported as a difference.</summary>
    public bool SubstitutePrinterFonts { get; set; }

    /// <summary>Creates an independent copy of these settings, including <see cref="Limits"/>.</summary>
    public CrystalReportLoadOptions Clone() => new() {
        OnReport = OnReport, ExpandOnDemandSubreports = ExpandOnDemandSubreports,
        FormatKey = _formatKey, UseSavedData = UseSavedData, MaxInputBytes = MaxInputBytes, Limits = Limits?.Clone(), DefaultMargin = DefaultMargin,
        DefaultPaperSize = DefaultPaperSize, SubstitutePrinterFonts = SubstitutePrinterFonts
    };

    internal int MarginTwips => checked((int)DefaultMargin.ToTwips());

    internal (int Width, int Height)? PaperTwips => DefaultPaperSize is { } size
        ? (checked((int)size.Width.ToTwips()), checked((int)size.Height.ToTwips())) : null;

    // A copy of the content limits carrying the file size limit, which is what the readers check.
    internal LegacyImportLimits EffectiveLimits() {
        LegacyImportLimits limits = Limits?.Clone() ?? new LegacyImportLimits();
        limits.MaxInputBytes = MaxInputBytes;
        limits.Validate();
        return limits;
    }

    internal void Validate() {
        if (MaxInputBytes < 1) throw new ArgumentOutOfRangeException(nameof(MaxInputBytes));
        if (DefaultMargin < OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(DefaultMargin));
        if (PaperTwips is { Width: <= 0 } or { Height: <= 0 }) throw new ArgumentOutOfRangeException(nameof(DefaultPaperSize));
    }
}
