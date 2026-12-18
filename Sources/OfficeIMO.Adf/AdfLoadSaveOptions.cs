namespace OfficeIMO.Adf;

/// <summary>
/// Options for <see cref="AdfDocument.Load(string, AdfLoadOptions?, CancellationToken)"/> and
/// <see cref="AdfDocument.Parse(string, AdfLoadOptions?, CancellationToken)"/>: the input size and the graph and text limits.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class AdfLoadOptions {
    private AdfProcessingOptions _limits = new AdfProcessingOptions();

    /// <summary>Receives the report when loading completes.</summary>
    public Action<OfficeConversionReport>? OnReport { get; set; }

    /// <summary>Maximum UTF-8 input size. Defaults to 16 MiB.</summary>
    public long MaxInputBytes { get; set; } = 16 * 1024 * 1024;

    /// <summary>Graph and text limits. Defaults to the standard ADF limits; its <see cref="AdfProcessingOptions.MaxInputBytes"/> is
    /// replaced by <see cref="MaxInputBytes"/>.</summary>
    public AdfProcessingOptions Limits {
        get => _limits;
        set => _limits = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Creates an independent copy.</summary>
    public AdfLoadOptions Clone() => new AdfLoadOptions { OnReport = OnReport, MaxInputBytes = MaxInputBytes, Limits = Limits.Clone() };

    // The checked limits one load works on, with this input limit.
    internal AdfProcessingOptions ToProcessing(CancellationToken cancellationToken) {
        AdfProcessingOptions limits = Limits.Clone();
        limits.MaxInputBytes = MaxInputBytes;
        return AdfProcessingOptions.Snapshot(limits, cancellationToken);
    }
}

/// <summary>
/// Options for <see cref="AdfDocument.Save(string, AdfSaveOptions?, CancellationToken)"/> and
/// <see cref="AdfDocument.ToJson(AdfSaveOptions?, CancellationToken)"/>: layout and output limits.
/// </summary>
/// <remarks><see cref="Limits"/> bounds the graph and the serialized size. ADF JSON has no culture-dependent values.</remarks>
[PowerForge.Fluent.Fluent]
public sealed class AdfSaveOptions : OfficeOutputOptions {
    private AdfProcessingOptions _limits = new AdfProcessingOptions();

    /// <summary>Whether the JSON is indented. Defaults to compact output.</summary>
    public bool Indented { get; set; }

    /// <summary>Graph, text and serialized-size limits. Defaults to the standard ADF limits.</summary>
    public AdfProcessingOptions Limits {
        get => _limits;
        set => _limits = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Creates an independent copy.</summary>
    public AdfSaveOptions Clone() => (AdfSaveOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new AdfSaveOptions { Indented = Indented, Limits = Limits.Clone() };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("ADF JSON");
        if (LossPolicy != OfficeLossPolicy.Report)
            throw new ArgumentException("ADF JSON text reports unsupported content through its limits, so LossPolicy must stay Report.", nameof(LossPolicy));
    }
}
