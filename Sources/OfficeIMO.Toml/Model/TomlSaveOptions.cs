using OfficeIMO.Core;

namespace OfficeIMO.Toml;

/// <summary>Settings for saving a <see cref="TomlDocument"/>. Only edited text changes; everything else is copied from the source.</summary>
/// <remarks>
/// A TOML save keeps the whole document, so <see cref="OfficeOutputOptions.LossPolicy"/> has nothing to refuse; it defaults to
/// <see cref="OfficeLossPolicy.Fail"/>, as on every save. <see cref="OfficeOutputOptions.FileConflict"/> applies to path saves and
/// <see cref="OfficeOutputOptions.MaxOutputBytes"/> limits the encoded output. TOML saves format no culture-dependent values and
/// report no progress, so <see cref="OfficeOutputOptions.Culture"/> and <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
public sealed class TomlSaveOptions : OfficeOutputOptions {
    /// <summary>Creates save options with the defaults.</summary>
    public TomlSaveOptions() {
        LossPolicy = OfficeLossPolicy.Fail;
    }

    /// <summary>Creates an independent copy.</summary>
    public TomlSaveOptions Clone() => (TomlSaveOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new TomlSaveOptions();
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("TOML");
        if (Progress != null) throw new ArgumentException("TOML saves report no progress, so Progress must stay null.", nameof(Progress));
    }

    /// <summary>The validated copy one save works on.</summary>
    internal static TomlSaveOptions Snapshot(TomlSaveOptions? options) {
        TomlSaveOptions copy = options?.Clone() ?? new TomlSaveOptions();
        copy.Validate();
        return copy;
    }
}
