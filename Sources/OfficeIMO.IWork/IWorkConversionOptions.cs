namespace OfficeIMO.IWork;

/// <summary>Controls how an opened iWork source is represented by a destination adapter.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.LossPolicy"/> defaults to <see cref="OfficeLossPolicy.Report"/>.
/// <see cref="OfficeOutputOptions.FileConflict"/> applies to saves with a path and <see cref="OfficeOutputOptions.MaxOutputBytes"/>
/// to every save. <see cref="OfficeOutputOptions.Culture"/> formats the numbers, dates and durations written as text in
/// Word and PowerPoint tables; null keeps them invariant. Excel cells hold typed values, which it does not change. The conversion
/// reports no progress, so <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class IWorkConversionOptions : OfficeOutputOptions {
    /// <summary>Gets or sets whether conversion prefers editable content or requires a particular representation.</summary>
    public IWorkConversionMode Mode { get; set; } = IWorkConversionMode.Auto;

    /// <summary>Gets or sets whether an adapter may keep recovered editable objects while reporting incomplete source or destination details.</summary>
    /// <remarks>Defaults to false. Package limits and destination bounds still apply. This does not promise complete content or visual fidelity.</remarks>
    public bool KeepPartialEditableContent { get; set; }

    /// <summary>Gets or sets whether visual fallback must use an asset known to cover the complete source.</summary>
    /// <remarks>Defaults to true. Set this to false explicitly when a first-page or composite preview is acceptable, and retain the conversion result to inspect its coverage report.</remarks>
    public bool RequireCompleteVisualCoverage { get; set; } = true;

    /// <summary>Gets or sets whether the Numbers adapter may normalize destination worksheet names using the Excel owner's collision-safe rules.</summary>
    /// <remarks>Defaults to false. Renames are reported and the original source sheet/table identity remains available on the conversion result.</remarks>
    public bool NormalizeWorksheetNames { get; set; }

    /// <summary>Returns a known destination omission that requires the explicit partial policy.</summary>
    internal string? FindUnacceptedDestinationOmission(IEnumerable<IWorkDiagnostic> diagnostics) =>
        KeepPartialEditableContent ? null : diagnostics.FirstOrDefault(diagnostic =>
            diagnostic.LossKind == global::OfficeIMO.OfficeConversionLossKind.Omission)?.Message;

    internal void ValidateVisualPreview(IWorkPreviewAsset? preview) {
        if (RequireCompleteVisualCoverage && preview?.Coverage != IWorkVisualCoverage.FullDocument) {
            throw new InvalidDataException("The source preview is not known to cover the complete document. Use editable reconstruction or explicitly permit incomplete visual coverage.");
        }
    }

    /// <summary>Creates an independent copy of these settings.</summary>
    public IWorkConversionOptions Clone() => (IWorkConversionOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new IWorkConversionOptions {
            Mode = Mode,
            KeepPartialEditableContent = KeepPartialEditableContent,
            RequireCompleteVisualCoverage = RequireCompleteVisualCoverage,
            NormalizeWorksheetNames = NormalizeWorksheetNames
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        if (Progress != null) throw new ArgumentException("iWork conversion reports no progress, so Progress must stay null.", nameof(Progress));
        if (!Enum.IsDefined(typeof(IWorkConversionMode), Mode))
            throw new ArgumentOutOfRangeException(nameof(Mode), "The conversion mode is not defined.");
    }

    /// <summary>The validated copy one conversion works on.</summary>
    internal static IWorkConversionOptions CreateEffective(IWorkConversionOptions? options) {
        IWorkConversionOptions effective = options?.Clone() ?? new IWorkConversionOptions();
        effective.Validate();
        return effective;
    }

    /// <summary>Returns the converted result, or disposes it and throws when the loss policy rejects its report.</summary>
    internal T ApplyLossPolicy<T>(T result, OfficeConversionReport report) where T : IDisposable {
        if (LossPolicy != OfficeLossPolicy.Fail || !report.HasLoss) return result;
        result.Dispose();
        report.ThrowIfLoss();
        return result;
    }
}
