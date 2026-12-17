namespace OfficeIMO.PowerPoint.OpenDocument;

/// <summary>Controls OpenDocument presentation (ODP) to PowerPoint conversion.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.LossPolicy"/> decides what happens to content the target format cannot hold, approximations included.
/// <see cref="OfficeOutputOptions.FileConflict"/> and <see cref="OfficeOutputOptions.MaxOutputBytes"/> apply when the call writes a file or
/// stream. The conversion formats no culture-dependent values and reports no progress, so <see cref="OfficeOutputOptions.Culture"/> and
/// <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class OdpPowerPointExportOptions : OfficeOutputOptions {
    /// <summary>Copy embedded images whose formats are supported by the target presentation model.</summary>
    public bool IncludeImages { get; set; } = true;
    /// <summary>Copy plain speaker-note text.</summary>
    public bool IncludeSpeakerNotes { get; set; } = true;
    /// <summary>Copy the common solid fill, outline, and text-run formatting subset.</summary>
    public bool IncludeBasicFormatting { get; set; } = true;

    /// <summary>Maximum rows allowed in a converted presentation table. Default: 4,096.</summary>
    public int MaxTableRows { get; set; } = 4_096;

    /// <summary>Maximum columns allowed in a converted presentation table. Default: 256.</summary>
    public int MaxTableColumns { get; set; } = 256;

    /// <summary>Creates an independent copy of these settings.</summary>
    public OdpPowerPointExportOptions Clone() => (OdpPowerPointExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new OdpPowerPointExportOptions {
            IncludeImages = IncludeImages,
            IncludeSpeakerNotes = IncludeSpeakerNotes,
            IncludeBasicFormatting = IncludeBasicFormatting,
            MaxTableRows = MaxTableRows,
            MaxTableColumns = MaxTableColumns
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("ODP to PowerPoint");
        if (Progress != null) throw new ArgumentException("ODP to PowerPoint conversion reports no progress, so Progress must stay null.", nameof(Progress));
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxTableRows, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxTableColumns, 1);
    }

    internal static OdpPowerPointExportOptions CreateEffective(OdpPowerPointExportOptions? options) {
        OdpPowerPointExportOptions effective = options?.Clone() ?? new OdpPowerPointExportOptions();
        effective.Validate();
        return effective;
    }
}
