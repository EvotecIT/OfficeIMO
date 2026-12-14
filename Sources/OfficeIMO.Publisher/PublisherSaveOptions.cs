namespace OfficeIMO.Publisher;

/// <summary>Native source-save fidelity, output bounds and destination-conflict policy.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.LossPolicy"/> defaults to <see cref="OfficeLossPolicy.Fail"/>: prepared output with possible or
/// unassessed loss throws, and <see cref="OfficeLossPolicy.Report"/> writes it anyway. Unsupported edits and unsafe source carriers
/// always fail. <see cref="OfficeOutputOptions.FileConflict"/> applies to path saves. <see cref="OfficeOutputOptions.MaxOutputBytes"/>
/// limits the native output, including the compound container, and defaults to 64 MiB. Publisher saves report no progress and format
/// no culture-dependent values, so <see cref="OfficeOutputOptions.Progress"/> and <see cref="OfficeOutputOptions.Culture"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class PublisherSaveOptions : OfficeOutputOptions {
    /// <summary>Default for <see cref="OfficeOutputOptions.MaxOutputBytes"/> on Publisher saves: 64 MiB.</summary>
    public static long DefaultMaxPublisherOutputBytes => 64L * 1024 * 1024;

    /// <summary>Creates save options that refuse loss and limit the output to 64 MiB.</summary>
    public PublisherSaveOptions() {
        LossPolicy = OfficeLossPolicy.Fail;
        MaxOutputBytes = DefaultMaxPublisherOutputBytes;
    }

    /// <summary>Creates an independent copy.</summary>
    public PublisherSaveOptions Clone() => (PublisherSaveOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new PublisherSaveOptions();
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Publisher");
        if (Progress != null) throw new ArgumentException("Publisher saves report no progress, so Progress must stay null.", nameof(Progress));
        if (MaxOutputBytes > int.MaxValue) throw new ArgumentOutOfRangeException(nameof(MaxOutputBytes), "Publisher output is limited to Int32.MaxValue bytes.");
    }

    /// <summary>The validated copy one save works on.</summary>
    internal static PublisherSaveOptions Snapshot(PublisherSaveOptions? options) {
        PublisherSaveOptions copy = options?.Clone() ?? new PublisherSaveOptions();
        copy.Validate();
        return copy;
    }
}
