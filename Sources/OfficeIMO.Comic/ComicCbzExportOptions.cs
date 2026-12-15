namespace OfficeIMO.Comic;

/// <summary>Controls how <see cref="ComicDocument.SaveAsCbz(string, ComicCbzExportOptions?, CancellationToken)"/> writes a comic as CBZ.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.LossPolicy"/> set to <see cref="OfficeLossPolicy.Fail"/> refuses a comic whose report lists
/// excluded files. <see cref="OfficeOutputOptions.MaxOutputBytes"/> defaults to 128 MiB here.
/// The writer reports no progress and formats no culture-dependent values, so <see cref="OfficeOutputOptions.Progress"/> and
/// <see cref="OfficeOutputOptions.Culture"/> must stay null.
/// </remarks>
public sealed class ComicCbzExportOptions : OfficeOutputOptions {
    /// <summary>Creates options with the comic output limit.</summary>
    public ComicCbzExportOptions() => MaxOutputBytes = ComicDocument.MaxInputBytes;

    /// <summary>Creates an independent copy.</summary>
    public ComicCbzExportOptions Clone() => (ComicCbzExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new ComicCbzExportOptions();
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("CBZ");
        if (Progress != null) throw new ArgumentException("CBZ export reports no progress, so Progress must stay null.", nameof(Progress));
    }

    internal static ComicCbzExportOptions Snapshot(ComicCbzExportOptions? options) {
        ComicCbzExportOptions effective = options?.Clone() ?? new ComicCbzExportOptions();
        effective.Validate();
        return effective;
    }
}
