namespace OfficeIMO.Mobi;

/// <summary>Controls how <see cref="MobiWriter"/> writes an EPUB as a standalone AZW3 ebook.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.LossPolicy"/> set to <see cref="OfficeLossPolicy.Fail"/> refuses the book before any bytes are
/// written when the report contains loss. <see cref="OfficeOutputOptions.MaxOutputBytes"/> defaults to
/// <see cref="MobiDocument.MaxInputBytes"/> here and cannot exceed it. The writer reports no progress and formats no
/// culture-dependent values, so <see cref="OfficeOutputOptions.Progress"/> and <see cref="OfficeOutputOptions.Culture"/> must stay null.
/// </remarks>
public sealed class EpubAzw3ExportOptions : OfficeOutputOptions {
    /// <summary>Creates options with the AZW3 output limit.</summary>
    public EpubAzw3ExportOptions() => MaxOutputBytes = MobiDocument.MaxInputBytes;

    /// <summary>Maximum EPUB package bytes read when the writer loads the EPUB from a stream. Defaults to <see cref="MobiDocument.MaxInputBytes"/>.</summary>
    public long MaxInputBytes { get; set; } = MobiDocument.MaxInputBytes;

    /// <summary>Creates an independent copy.</summary>
    public EpubAzw3ExportOptions Clone() => (EpubAzw3ExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new EpubAzw3ExportOptions { MaxInputBytes = MaxInputBytes };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("AZW3");
        if (Progress != null) throw new ArgumentException("AZW3 export reports no progress, so Progress must stay null.", nameof(Progress));
        if (MaxInputBytes < 1L) throw new ArgumentOutOfRangeException(nameof(MaxInputBytes), "The input byte limit must be positive.");
    }

    internal static EpubAzw3ExportOptions Snapshot(EpubAzw3ExportOptions? options) {
        EpubAzw3ExportOptions effective = options?.Clone() ?? new EpubAzw3ExportOptions();
        effective.Validate();
        return effective;
    }
}
