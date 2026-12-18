namespace OfficeIMO.AsciiDoc;

/// <summary>Explicit preprocessing options for attributes, conditionals, and includes.</summary>
[PowerForge.Fluent.Fluent]
public sealed class AsciiDocProcessorOptions {
    /// <summary>Named profile assigned to the original and processed documents.</summary>
    public AsciiDocDocumentProfile Profile { get; set; } = AsciiDocDocumentProfile.OfficeIMO;

    /// <summary>
    /// Creates bounded processing options for the requested profile. Includes and custom extensions remain disabled
    /// until a caller supplies an explicit resolver or registry.
    /// </summary>
    public static AsciiDocProcessorOptions CreateProfile(AsciiDocDocumentProfile profile) =>
        profile switch {
            AsciiDocDocumentProfile.OfficeIMO => new AsciiDocProcessorOptions(),
            AsciiDocDocumentProfile.PreserveOnly => new AsciiDocProcessorOptions {
                Profile = AsciiDocDocumentProfile.PreserveOnly
            },
            _ => throw new ArgumentOutOfRangeException(nameof(profile), profile, "Unknown AsciiDoc document profile.")
        };

    /// <summary>Initial document attributes.</summary>
    public IReadOnlyDictionary<string, string>? Attributes { get; set; }

    /// <summary>Optional source identifier or primary file path.</summary>
    public string? SourceName { get; set; }

    /// <summary>Include resolver. Null disables all include reads.</summary>
    public IAsciiDocIncludeResolver? IncludeResolver { get; set; }

    /// <summary>Maximum nested includes.</summary>
    public int MaxIncludeDepth { get; set; } = 16;

    /// <summary>Maximum resolved include files.</summary>
    public int MaxIncludeCount { get; set; } = 256;

    /// <summary>Maximum total characters returned by include resolvers.</summary>
    public int MaxIncludedCharacters { get; set; } = 16 * 1024 * 1024;

    /// <summary>Maximum characters in the processed source.</summary>
    public int MaxOutputLength { get; set; } = 64 * 1024 * 1024;

    /// <summary>Attribute expansion behavior.</summary>
    public AsciiDocUndefinedAttributeBehavior UndefinedAttributeBehavior { get; set; } = AsciiDocUndefinedAttributeBehavior.Preserve;

    /// <summary>Explicit custom processors. Null means no extensions.</summary>
    public AsciiDocExtensionRegistry? Extensions { get; set; }

    /// <summary>Maximum custom directive invocations.</summary>
    public int MaxExtensionInvocations { get; set; } = 256;
}

/// <summary>Diagnostic from explicit preprocessing.</summary>
public sealed class AsciiDocProcessingDiagnostic : IOfficeDiagnostic {
    internal AsciiDocProcessingDiagnostic(
        string code,
        OfficeDiagnosticSeverity severity,
        string message,
        string? sourceName,
        int line) {
        Code = code;
        Severity = severity;
        Message = message;
        SourceName = sourceName;
        Line = line;
    }

    /// <summary>Stable diagnostic code.</summary>
    public string Code { get; }

    /// <summary>Severity.</summary>
    public OfficeDiagnosticSeverity Severity { get; }

    /// <summary>Message.</summary>
    public string Message { get; }

    /// <summary>Source identifier, when known.</summary>
    public string? SourceName { get; }

    /// <summary>One-based source line.</summary>
    public int Line { get; }
}

/// <summary>Original and explicitly processed AsciiDoc views.</summary>
public sealed class AsciiDocProcessingResult {
    internal AsciiDocProcessingResult(
        AsciiDocDocument sourceDocument,
        AsciiDocDocument document,
        string processedSource,
        AsciiDocDocumentAttributes attributes,
        IReadOnlyList<AsciiDocProcessingDiagnostic> diagnostics,
        AsciiDocProcessingSourceMap sourceMap) {
        SourceDocument = sourceDocument;
        Document = document;
        ProcessedSource = processedSource;
        Attributes = attributes;
        Diagnostics = Array.AsReadOnly(diagnostics.ToArray());
        SourceMap = sourceMap;
    }

    /// <summary>Lossless unprocessed source document.</summary>
    public AsciiDocDocument SourceDocument { get; }

    /// <summary>Lossless document parsed from processed source.</summary>
    public AsciiDocDocument Document { get; }

    /// <summary>Expanded source passed to <see cref="Document"/>.</summary>
    public string ProcessedSource { get; }

    /// <summary>Maps processed offsets to original root/include lines and producing directives.</summary>
    public AsciiDocProcessingSourceMap SourceMap { get; }

    /// <summary>Effective attributes after preprocessing.</summary>
    public AsciiDocDocumentAttributes Attributes { get; }

    /// <summary>Processing diagnostics.</summary>
    public IReadOnlyList<AsciiDocProcessingDiagnostic> Diagnostics { get; }

    /// <summary>True when a processing error occurred.</summary>
    public bool HasErrors => Diagnostics.Any(static diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Error);
}
