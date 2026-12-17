namespace OfficeIMO.Adf;

/// <summary>Options for <see cref="AdfDocument.Parse(string, AdfLoadOptions?, CancellationToken)"/>: the input, graph and text limits.</summary>
public sealed class AdfLoadOptions : AdfProcessingOptions {
    /// <summary>Receives the report when parsing completes.</summary>
    public Action<OfficeConversionReport>? OnReport { get; set; }

    /// <summary>Creates an independent copy.</summary>
    public new AdfLoadOptions Clone() => (AdfLoadOptions)base.Clone();
}

/// <summary>Options for <see cref="AdfDocument.ToJson(AdfSaveOptions?, CancellationToken)"/>: layout and output limits.</summary>
/// <remarks>The JSON is returned as text, so the local output settings of <see cref="OfficeOutputOptions"/> stay at their defaults;
/// <see cref="Limits"/> bounds the graph and the serialized size.</remarks>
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
        RejectLocalOutputSettings("ADF JSON text");
        if (LossPolicy != OfficeLossPolicy.Report)
            throw new ArgumentException("ADF JSON text reports unsupported content through its limits, so LossPolicy must stay Report.", nameof(LossPolicy));
    }
}
