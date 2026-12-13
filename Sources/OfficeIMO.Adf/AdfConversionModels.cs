namespace OfficeIMO.Adf;

/// <summary>Severity of a lossy or noteworthy conversion decision.</summary>
public enum AdfConversionSeverity {
    /// <summary>Records a decision without marking the conversion as lossy.</summary>
    Information,
    /// <summary>Marks a conversion decision that requires fidelity review.</summary>
    Warning,
    /// <summary>Marks an error-level conversion diagnostic.</summary>
    Error,
}

/// <summary>A conversion decision recorded for fidelity review.</summary>
public sealed class AdfConversionDiagnostic {
    /// <summary>Creates a diagnostic to include in a conversion report.</summary>
    /// <param name="code">Non-empty identifier for the conversion decision.</param>
    /// <param name="path">Location associated with the decision; use <c>$</c> for the document root.</param>
    /// <param name="message">Non-empty explanation for a reader of the report.</param>
    /// <param name="severity">Severity used by the report's fidelity and error checks.</param>
    public AdfConversionDiagnostic(string code, string path, string message, AdfConversionSeverity severity) {
        ArgumentException.ThrowIfNullOrWhiteSpace(code);
        ArgumentNullException.ThrowIfNull(path);
        ArgumentException.ThrowIfNullOrWhiteSpace(message);
        Code = code;
        Path = path;
        Message = message;
        Severity = severity;
        LossKind = ResolveLossKind(code, severity);
    }

    /// <summary>Creates a diagnostic with an explicit fidelity-loss category.</summary>
    /// <param name="code">Non-empty identifier for the conversion decision.</param>
    /// <param name="path">Location associated with the decision; use <c>$</c> for the document root.</param>
    /// <param name="message">Non-empty explanation for a reader of the report.</param>
    /// <param name="severity">Severity used by the report's fidelity and error checks.</param>
    /// <param name="lossKind">Exact fidelity-loss category.</param>
    public AdfConversionDiagnostic(
        string code,
        string path,
        string message,
        AdfConversionSeverity severity,
        OfficeConversionLossKind lossKind)
        : this(code, path, message, severity) => LossKind =
            severity == AdfConversionSeverity.Error
                ? OfficeConversionLossKind.Failure
                : lossKind;

    /// <summary>Gets the diagnostic identifier supplied by the converter or caller.</summary>
    public string Code { get; }

    /// <summary>Gets the location associated with the decision, typically a JSON-style ADF path.</summary>
    public string Path { get; }

    /// <summary>Gets the human-readable explanation of the conversion decision.</summary>
    public string Message { get; }

    /// <summary>Gets the severity used when evaluating fidelity and errors in a report.</summary>
    public AdfConversionSeverity Severity { get; }

    /// <summary>Gets the exact fidelity-loss category represented by this diagnostic.</summary>
    public OfficeConversionLossKind LossKind { get; }

    private static OfficeConversionLossKind ResolveLossKind(
        string code,
        AdfConversionSeverity severity) {
        if (severity == AdfConversionSeverity.Information) return OfficeConversionLossKind.None;
        if (severity == AdfConversionSeverity.Error) return OfficeConversionLossKind.Failure;
        return code switch {
            "MARKDOWN_UNSUPPORTED_BLOCK" or
            "MARKDOWN_UNSUPPORTED_INLINE" or
            "MARKDOWN_IMAGE_PROPERTIES_DROPPED" or
            "MARKDOWN_IMAGE_TITLE_DROPPED" or
            "MARKDOWN_INLINE_IMAGE_PROJECTED" or
            "ADF_ROOT_PROPERTIES_DROPPED" or
            "ADF_EMPTY_PARAGRAPH_DROPPED" or
            "ADF_HEADING_PROPERTIES_DROPPED" or
            "ADF_CODE_PROPERTIES_DROPPED" or
            "ADF_UNSUPPORTED_NODE" or
            "ADF_TABLE_ATTRIBUTES_DROPPED" or
            "ADF_TABLE_CELL_ATTRIBUTES_DROPPED" or
            "ADF_LINK_ATTRIBUTES_DROPPED" or
            "ADF_TASK_LOCAL_IDS_REGENERATED" => OfficeConversionLossKind.Omission,
            "ADF_NODE_PROPERTIES_DROPPED" or
            "ADF_MARK_PROPERTIES_DROPPED" or
            "ADF_BLOCK_MARKS_DROPPED" or
            "ADF_INLINE_PROJECTED" or
            "ADF_CARD_PROJECTED" or
            "ADF_MEDIA_PROJECTED" or
            "ADF_UNSUPPORTED_INLINE" or
            "ADF_UNSUPPORTED_INLINE_OMITTED" or
            "ADF_EXTENSION_RESOLVED" or
            "MARKDOWN_EMPTY_BLOCK_OMITTED" => OfficeConversionLossKind.Omission,
            _ => OfficeConversionLossKind.Approximation
        };
    }
}

/// <summary>Operation-scoped conversion evidence.</summary>
public sealed class AdfConversionReport : OfficeConversionReport {
    /// <summary>Creates a report by copying the supplied diagnostic sequence.</summary>
    /// <param name="diagnostics">NativeDiagnostics to include in the report; an empty sequence is allowed.</param>
    public AdfConversionReport(IEnumerable<AdfConversionDiagnostic> diagnostics) {
        NativeDiagnostics = Array.AsReadOnly(diagnostics?.ToArray() ?? throw new ArgumentNullException(nameof(diagnostics)));
        FidelityDiagnostics = Array.AsReadOnly(NativeDiagnostics.Select(static diagnostic =>
            new global::OfficeIMO.OfficeDiagnostic(
                diagnostic.Code,
                diagnostic.LossKind == global::OfficeIMO.OfficeConversionLossKind.None ? global::OfficeIMO.OfficeDiagnosticSeverity.Information : global::OfficeIMO.OfficeDiagnosticSeverity.Warning,
                diagnostic.Message,
                diagnostic.Path,
                "OfficeIMO.Adf",
                diagnostic.LossKind)).ToArray());
    }
    /// <summary>Gets a report with no diagnostics, which is considered lossless.</summary>
    public static AdfConversionReport Empty { get; } = new AdfConversionReport(Array.Empty<AdfConversionDiagnostic>());
    /// <summary>Gets the diagnostics captured when this report was created.</summary>
    /// <remarks>The collection is an immutable snapshot of the constructor input.</remarks>
    public IReadOnlyList<AdfConversionDiagnostic> NativeDiagnostics { get; }

    /// <summary>Gets category-preserving conversion diagnostics.</summary>
    protected override IReadOnlyList<global::OfficeIMO.OfficeDiagnostic> GetDiagnostics() => FidelityDiagnostics;
    private IReadOnlyList<global::OfficeIMO.OfficeDiagnostic> FidelityDiagnostics { get; }

    /// <summary>Gets whether every diagnostic is informational; an empty report is also lossless.</summary>
    public bool IsLossless => FidelityDiagnostics.All(item => item.LossKind == OfficeConversionLossKind.None);

    /// <summary>Gets whether at least one diagnostic has <see cref="AdfConversionSeverity.Error"/> severity.</summary>
    public bool HasErrors => NativeDiagnostics.Any(item => item.Severity == AdfConversionSeverity.Error);
    /// <inheritdoc />
    public override bool HasLoss => !IsLossless;

    /// <inheritdoc />
    protected override OfficeConversionException CreateLossException() => new OfficeConversionException("The ADF conversion reported possible content loss. Inspect Report.Diagnostics for details.", this);
}

/// <summary>A converted value and its fidelity report.</summary>
public sealed class AdfConversionResult<T> : OfficeConversionResult<T> where T : class {
    /// <summary>Gets the typed conversion report.</summary>
    public new AdfConversionReport Report => (AdfConversionReport)base.Report;

    internal AdfConversionResult(T value, IReadOnlyList<AdfConversionDiagnostic> diagnostics)
        : base(value, new AdfConversionReport(diagnostics)) { }
}

/// <summary>Options for converting ADF to and from Markdown and HTML.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.LossPolicy"/> defaults to <see cref="OfficeLossPolicy.Report"/>, and
/// <see cref="OfficeOutputOptions.MaxOutputBytes"/> limits converted Markdown and HTML text as UTF-8. The conversions return values in memory, so
/// <see cref="OfficeOutputOptions.FileConflict"/> has no effect, and <see cref="OfficeOutputOptions.Culture"/> and
/// <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
public sealed class AdfConversionOptions : OfficeOutputOptions {
    private AdfProcessingOptions _limits = new AdfProcessingOptions();

    /// <summary>Input, graph and text limits for the conversion. Never null.</summary>
    public AdfProcessingOptions Limits {
        get => _limits;
        set => _limits = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>What ADF to Markdown writes for an unsupported node with no projectable text. Defaults to <see cref="OfficeUnsupportedContentMode.Omit"/>; <see cref="OfficeUnsupportedContentMode.Keep"/> writes a visible placeholder that names the node.</summary>
    public OfficeUnsupportedContentMode UnsupportedContent { get; set; } = OfficeUnsupportedContentMode.Omit;

    /// <summary>Optional caller-owned projection for extension nodes. Returning null uses the normal fallback. Native extension metadata remains in the ADF model.</summary>
    /// <remarks>Handles extension, bodiedExtension and inlineExtension nodes. An inline projection must contain at most one paragraph.</remarks>
    public Func<AdfNode, OfficeIMO.Markdown.MarkdownDocument?>? ExtensionResolver { get; set; }

    /// <summary>Optional factory for task localId values, called with a stable structural path. Values must be nonempty and unique within a conversion. The default derives deterministic IDs from the document content and path.</summary>
    public Func<string, string>? LocalIdFactory { get; set; }

    /// <summary>Optional validation of generated ADF, including a full-schema contract and caller-defined destination policy. Null skips it.</summary>
    /// <remarks>Validation errors appear in the conversion report. The generated document remains available for inspection and editing unless <see cref="OfficeOutputOptions.LossPolicy"/> is <see cref="OfficeLossPolicy.Fail"/>.</remarks>
    public AdfValidationOptions? DestinationValidation { get; set; }

    /// <summary>Creates an independent copy.</summary>
    public AdfConversionOptions Clone() => (AdfConversionOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new AdfConversionOptions {
            Limits = Limits.Clone(),
            UnsupportedContent = UnsupportedContent,
            ExtensionResolver = ExtensionResolver,
            LocalIdFactory = LocalIdFactory,
            DestinationValidation = DestinationValidation?.Clone()
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("ADF");
        if (Progress != null) throw new ArgumentException("ADF conversion reports no progress, so Progress must stay null.", nameof(Progress));
        if (!Enum.IsDefined(typeof(OfficeUnsupportedContentMode), UnsupportedContent)) throw new ArgumentOutOfRangeException(nameof(UnsupportedContent));
        _ = AdfProcessingOptions.Snapshot(Limits, CancellationToken.None);
        if (DestinationValidation != null) _ = AdfProcessingOptions.Snapshot(DestinationValidation, CancellationToken.None);
    }

    /// <summary>The validated copy one conversion works on, with the operation's token on its limits.</summary>
    internal static AdfConversionOptions CreateEffective(AdfConversionOptions? options, CancellationToken cancellationToken) {
        AdfConversionOptions effective = options?.Clone() ?? new AdfConversionOptions();
        effective.Validate();
        effective.Limits = AdfProcessingOptions.Snapshot(effective.Limits, cancellationToken);
        return effective;
    }
}
