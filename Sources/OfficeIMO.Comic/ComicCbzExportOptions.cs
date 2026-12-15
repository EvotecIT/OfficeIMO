namespace OfficeIMO.Comic;

/// <summary>Controls how <see cref="ComicWriter"/> rewrites a comic archive as CBZ.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.LossPolicy"/> set to <see cref="OfficeLossPolicy.Fail"/> refuses a comic whose report lists
/// excluded files. <see cref="OfficeOutputOptions.MaxOutputBytes"/> defaults to <see cref="ComicDocument.MaxInputBytes"/> here.
/// The writer reports no progress and formats no culture-dependent values, so <see cref="OfficeOutputOptions.Progress"/> and
/// <see cref="OfficeOutputOptions.Culture"/> must stay null.
/// </remarks>
public sealed class ComicCbzExportOptions : OfficeOutputOptions {
    /// <summary>Creates options with the comic output limit.</summary>
    public ComicCbzExportOptions() => MaxOutputBytes = ComicDocument.MaxInputBytes;

    /// <summary>Original file name. Its extension selects the source container, as for <see cref="ComicLoadOptions.SourceName"/>.
    /// Null uses <c>comic.cbz</c>, or <c>comic.cbr</c> for a RAR5 volume set.</summary>
    public string? SourceName { get; set; }

    /// <summary>Maximum compressed input bytes. Defaults to <see cref="ComicDocument.MaxInputBytes"/>; CBT, CB7 and RAR-backed CBR
    /// accept a higher explicit limit, CBZ and ZIP-backed CBR stay capped at it.</summary>
    public long MaxInputBytes { get; set; } = ComicDocument.MaxInputBytes;

    /// <summary>Password for a source comic with supported archive encryption.</summary>
    public string? Password { get; set; }

    /// <summary>Creates an independent copy.</summary>
    public ComicCbzExportOptions Clone() => (ComicCbzExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new ComicCbzExportOptions { SourceName = SourceName, MaxInputBytes = MaxInputBytes, Password = Password };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("CBZ");
        if (Progress != null) throw new ArgumentException("CBZ export reports no progress, so Progress must stay null.", nameof(Progress));
        if (MaxInputBytes < 1L) throw new ArgumentOutOfRangeException(nameof(MaxInputBytes), "The input byte limit must be positive.");
        if (SourceName != null && string.IsNullOrWhiteSpace(SourceName))
            throw new ArgumentException("The source name must not be blank.", nameof(SourceName));
    }

    internal static ComicCbzExportOptions Snapshot(ComicCbzExportOptions? options) {
        ComicCbzExportOptions effective = options?.Clone() ?? new ComicCbzExportOptions();
        effective.Validate();
        return effective;
    }
}
