namespace OfficeIMO.Xps;

/// <summary>Controls how an XPS or OpenXPS document is saved.</summary>
/// <remarks>
/// A save keeps every loaded package part, so <see cref="OfficeOutputOptions.LossPolicy"/> has nothing to refuse; it defaults to
/// <see cref="OfficeLossPolicy.Fail"/>, as on every save. A digitally signed package is never rewritten.
/// <see cref="OfficeOutputOptions.FileConflict"/> applies to path saves and <see cref="OfficeOutputOptions.MaxOutputBytes"/> limits the
/// package. XPS saves report no progress and format no culture-dependent values, so <see cref="OfficeOutputOptions.Progress"/> and
/// <see cref="OfficeOutputOptions.Culture"/> must stay null.
/// </remarks>
public sealed class XpsSaveOptions : OfficeOutputOptions {
    /// <summary>Creates save options that refuse loss.</summary>
    public XpsSaveOptions() {
        LossPolicy = OfficeLossPolicy.Fail;
    }

    /// <summary>Creates an independent copy.</summary>
    public XpsSaveOptions Clone() => (XpsSaveOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = (XpsSaveOptions)MemberwiseClone();
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("XPS");
        if (Progress != null) throw new ArgumentException("XPS saves report no progress, so Progress must stay null.", nameof(Progress));
    }

    /// <summary>The validated copy one save works on.</summary>
    internal static XpsSaveOptions Snapshot(XpsSaveOptions? options) {
        XpsSaveOptions copy = options?.Clone() ?? new XpsSaveOptions();
        copy.Validate();
        return copy;
    }
}
