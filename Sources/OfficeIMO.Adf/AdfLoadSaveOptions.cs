namespace OfficeIMO.Adf;

/// <summary>Options for <see cref="AdfDocument.Parse(string, AdfLoadOptions?, CancellationToken)"/>: the input, graph and text limits.</summary>
public sealed class AdfLoadOptions : AdfProcessingOptions {
    /// <summary>Creates an independent copy.</summary>
    public new AdfLoadOptions Clone() => (AdfLoadOptions)base.Clone();
}

/// <summary>Options for <see cref="AdfDocument.ToJson(AdfSaveOptions?, CancellationToken)"/>: layout and output limits.</summary>
public sealed class AdfSaveOptions : AdfProcessingOptions {
    /// <summary>Whether the JSON is indented. Defaults to compact output.</summary>
    public bool Indented { get; set; }

    /// <summary>Creates an independent copy.</summary>
    public new AdfSaveOptions Clone() => (AdfSaveOptions)base.Clone();
}
