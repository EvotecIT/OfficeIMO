namespace OfficeIMO.Adf;

/// <summary>A conversion decision recorded for fidelity review.</summary>
public sealed class AdfConversionDiagnostic : IOfficeDiagnostic {
    /// <summary>Creates a diagnostic to include in a conversion report.</summary>
    /// <param name="code">Non-empty identifier for the conversion decision.</param>
    /// <param name="path">Location associated with the decision; use <c>$</c> for the document root.</param>
    /// <param name="message">Non-empty explanation for a reader of the report.</param>
    /// <param name="severity">Severity used by the report's fidelity and error checks.</param>
    public AdfConversionDiagnostic(string code, string path, string message, OfficeDiagnosticSeverity severity) {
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
        OfficeDiagnosticSeverity severity,
        OfficeConversionLossKind lossKind)
        : this(code, path, message, severity) => LossKind =
            severity == OfficeDiagnosticSeverity.Error
                ? OfficeConversionLossKind.Failure
                : lossKind;

    /// <summary>Gets the diagnostic identifier supplied by the converter or caller.</summary>
    public string Code { get; }

    /// <summary>Gets the location associated with the decision, typically a JSON-style ADF path.</summary>
    public string Path { get; }

    /// <summary>Gets the human-readable explanation of the conversion decision.</summary>
    public string Message { get; }

    /// <summary>Gets the severity used when evaluating fidelity and errors in a report.</summary>
    public OfficeDiagnosticSeverity Severity { get; }

    /// <summary>Gets the exact fidelity-loss category represented by this diagnostic.</summary>
    public OfficeConversionLossKind LossKind { get; }

    private static OfficeConversionLossKind ResolveLossKind(
        string code,
        OfficeDiagnosticSeverity severity) {
        if (severity == OfficeDiagnosticSeverity.Information) return OfficeConversionLossKind.None;
        if (severity == OfficeDiagnosticSeverity.Error) return OfficeConversionLossKind.Failure;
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

    /// <summary>Gets whether at least one diagnostic has <see cref="OfficeDiagnosticSeverity.Error"/> severity.</summary>
    public bool HasErrors => NativeDiagnostics.Any(item => item.Severity == OfficeDiagnosticSeverity.Error);
    /// <inheritdoc />
    public override bool HasLoss => !IsLossless;

    /// <inheritdoc />
    protected override OfficeConversionException CreateLossException() => new OfficeConversionException("The ADF conversion reported possible content loss. Inspect Report.Diagnostics for details.", this);
}

/// <summary>The settings one ADF conversion runs with, built from the public options of its direction.</summary>
internal sealed class AdfConversionOptions {
    internal AdfProcessingOptions Limits { get; set; } = new AdfProcessingOptions();
    internal OfficeUnsupportedContentMode UnsupportedContent { get; set; } = OfficeUnsupportedContentMode.Omit;
    internal Func<AdfNode, OfficeIMO.Markdown.MarkdownDocument?>? ExtensionResolver { get; set; }
    internal Func<string, string>? LocalIdFactory { get; set; }
    internal AdfValidationOptions? DestinationValidation { get; set; }
    internal OfficeLossPolicy LossPolicy { get; set; }
    internal System.Globalization.CultureInfo? Culture { get; set; }
    internal long MaxOutputBytes { get; set; } = OfficeOutputOptions.DefaultMaxOutputBytes;
    /// <summary>The tables this conversion has written as Markdown text, in document order.</summary>
    internal List<AdfTableLayout> TableLayouts { get; } = new List<AdfTableLayout>();
    /// <summary>The number of tables around the content that is being written.</summary>
    internal int OpenTables { get; set; }

    /// <summary>Validates the caller's options and returns the snapshot one conversion works on, with the operation's token on its limits.</summary>
    internal static AdfConversionOptions Create(OfficeOutputOptions? options, AdfProcessingOptions? limits, CancellationToken cancellationToken) {
        options?.Validate();
        return new AdfConversionOptions {
            Limits = AdfProcessingOptions.Snapshot(limits ?? new AdfProcessingOptions(), cancellationToken),
            LossPolicy = options?.LossPolicy ?? OfficeLossPolicy.Report,
            Culture = options?.Culture is { IsReadOnly: false } custom ? (System.Globalization.CultureInfo)custom.Clone() : options?.Culture,
            MaxOutputBytes = options?.MaxOutputBytes ?? OfficeOutputOptions.DefaultMaxOutputBytes
        };
    }
}
