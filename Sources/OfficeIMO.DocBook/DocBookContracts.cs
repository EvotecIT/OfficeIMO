using OfficeIMO.Core;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.DocBook;

/// <summary>Exact writer and bounded-validation profiles supported by OfficeIMO.DocBook.</summary>
public enum DocBookProfile {
    /// <summary>DocBook XML 4.5 DTD profile.</summary>
    DocBook45,
    /// <summary>DocBook 5.2 non-XInclude RELAX NG plus Schematron profile.</summary>
    DocBook52
}

/// <summary>Supported document roots.</summary>
public enum DocBookDocumentKind {
    /// <summary>Article root.</summary>
    Article,
    /// <summary>Book root.</summary>
    Book
}

/// <summary>Common structures with typed authoring support.</summary>
public enum DocBookNodeKind {
    /// <summary>Preserved extension outside the typed profile.</summary>
    Unknown,
    /// <summary>Metadata container.</summary>
    Info,
    /// <summary>Title.</summary>
    Title,
    /// <summary>Subtitle.</summary>
    Subtitle,
    /// <summary>Author metadata.</summary>
    Author,
    /// <summary>Section.</summary>
    Section,
    /// <summary>Paragraph.</summary>
    Paragraph,
    /// <summary>Unordered list.</summary>
    ItemizedList,
    /// <summary>Ordered list.</summary>
    OrderedList,
    /// <summary>Variable or definition list.</summary>
    VariableList,
    /// <summary>List item.</summary>
    ListItem,
    /// <summary>Table.</summary>
    Table,
    /// <summary>CALS table group.</summary>
    TableGroup,
    /// <summary>Table head.</summary>
    TableHead,
    /// <summary>Table body.</summary>
    TableBody,
    /// <summary>Table row.</summary>
    Row,
    /// <summary>Table cell entry.</summary>
    Entry,
    /// <summary>Program listing.</summary>
    ProgramListing,
    /// <summary>Screen or terminal content.</summary>
    Screen,
    /// <summary>Link.</summary>
    Link,
    /// <summary>Cross-reference.</summary>
    CrossReference,
    /// <summary>Note admonition.</summary>
    Note,
    /// <summary>Tip admonition.</summary>
    Tip,
    /// <summary>Important admonition.</summary>
    Important,
    /// <summary>Caution admonition.</summary>
    Caution,
    /// <summary>Warning admonition.</summary>
    Warning,
    /// <summary>Figure.</summary>
    Figure,
    /// <summary>Media object.</summary>
    MediaObject,
    /// <summary>Image object.</summary>
    ImageObject,
    /// <summary>Image data.</summary>
    ImageData,
    /// <summary>Caption.</summary>
    Caption,
    /// <summary>Index.</summary>
    Index,
    /// <summary>Index term.</summary>
    IndexTerm
}

/// <summary>Official identifiers associated with one exact schema profile.</summary>
public sealed class DocBookSchemaProfile {
    /// <summary>OfficeIMO profile selector.</summary>
    public DocBookProfile Profile { get; }
    /// <summary>DocBook namespace, empty for 4.5.</summary>
    public string NamespaceUri { get; }
    /// <summary>DTD public identifier when applicable.</summary>
    public string? DtdPublicId { get; }
    /// <summary>DTD system identifier when applicable.</summary>
    public string? DtdSystemId { get; }
    /// <summary>Normative RELAX NG schema URI when applicable.</summary>
    public string? RelaxNgUri { get; }
    /// <summary>Normative Schematron rules URI when applicable.</summary>
    public string? SchematronUri { get; }

    internal DocBookSchemaProfile(DocBookProfile profile, string ns, string? publicId, string? systemId, string? rng, string? schematron) {
        Profile = profile; NamespaceUri = ns; DtdPublicId = publicId; DtdSystemId = systemId; RelaxNgUri = rng; SchematronUri = schematron;
    }
}

/// <summary>Exact schema identifiers exposed by the product.</summary>
public static class DocBookSchemaProfiles {
    /// <summary>DocBook XML 4.5 DTD profile.</summary>
    public static DocBookSchemaProfile DocBook45 { get; } = new DocBookSchemaProfile(
        DocBookProfile.DocBook45, string.Empty, "-//OASIS//DTD DocBook XML V4.5//EN",
        "http://www.oasis-open.org/docbook/xml/4.5/docbookx.dtd", null, null);

    /// <summary>DocBook 5.2 non-XInclude RELAX NG plus Schematron profile.</summary>
    public static DocBookSchemaProfile DocBook52 { get; } = new DocBookSchemaProfile(
        DocBookProfile.DocBook52, "http://docbook.org/ns/docbook", null, null,
        "https://docs.oasis-open.org/docbook/docbook/v5.2/os/rng/docbook.rng",
        "https://docs.oasis-open.org/docbook/docbook/v5.2/os/sch/docbook.sch");

    /// <summary>Returns the exact schema identifiers for a profile.</summary>
    public static DocBookSchemaProfile Get(DocBookProfile profile) {
        switch (profile) {
            case DocBookProfile.DocBook45: return DocBook45;
            case DocBookProfile.DocBook52: return DocBook52;
            default: throw new ArgumentOutOfRangeException(nameof(profile));
        }
    }
}

/// <summary>Root kind and writer profile for <see cref="DocBookDocument.Create(DocBookCreateOptions?)"/>.</summary>
[PowerForge.Fluent.Fluent]
public sealed class DocBookCreateOptions {
    /// <summary>The root element: an article or a book. Defaults to <see cref="DocBookDocumentKind.Article"/>.</summary>
    public DocBookDocumentKind Kind { get; set; } = DocBookDocumentKind.Article;
    /// <summary>The exact writer profile. Defaults to <see cref="DocBookProfile.DocBook52"/>.</summary>
    public DocBookProfile Profile { get; set; } = DocBookProfile.DocBook52;
}

/// <summary>Controls secure DocBook parsing limits.</summary>
[PowerForge.Fluent.Fluent]
public sealed class DocBookLoadOptions {
    /// <summary>Receives the report once when a load completes, including when there are no diagnostics.</summary>
    public Action<OfficeConversionReport>? OnReport { get; set; }

    /// <summary>Maximum encoded input size. Defaults to 32 MiB.</summary>
    public long MaxInputBytes { get; set; } = 32L * 1024L * 1024L;
    /// <summary>Maximum XML characters.</summary>
    public long MaxXmlCharacters { get; set; } = 32_000_000L;
    /// <summary>Maximum XML element depth.</summary>
    public int MaxDepth { get; set; } = 256;
    /// <summary>Maximum element count.</summary>
    public int MaxElements { get; set; } = 250_000;
    /// <summary>Maximum attribute count.</summary>
    public int MaxAttributes { get; set; } = 1_000_000;
    /// <summary>Maximum characters produced by bounded internal general-entity expansion. External resolution is disabled; external and parameter entity declarations in internal subsets are rejected.</summary>
    public long MaxCharactersFromEntities { get; set; } = 4096;

    internal void Validate() {
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxInputBytes, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxXmlCharacters, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxDepth, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxElements, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxAttributes, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxCharactersFromEntities, 1);
    }
}

/// <summary>Controls DocBook serialization.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.LossPolicy"/> defaults to <see cref="OfficeLossPolicy.Fail"/>, as on every save.
/// <see cref="OfficeOutputOptions.FileConflict"/> applies to path saves and <see cref="OfficeOutputOptions.MaxOutputBytes"/> limits the encoded output.
/// DocBook saves format no culture-dependent values and report no progress, so <see cref="OfficeOutputOptions.Culture"/> and <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class DocBookSaveOptions : OfficeOutputOptions {
    /// <summary>Creates save options with the defaults.</summary>
    public DocBookSaveOptions() {
        LossPolicy = OfficeLossPolicy.Fail;
    }

    /// <summary>Pretty-prints changed XML. Defaults to true.</summary>
    public bool Indent { get; set; } = true;

    /// <summary>Emits an unchanged parsed document byte-for-byte. Defaults to true.</summary>
    public bool PreserveUnchangedSource { get; set; } = true;

    /// <summary>Creates an independent copy.</summary>
    public DocBookSaveOptions Clone() => (DocBookSaveOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new DocBookSaveOptions {
            Indent = Indent,
            PreserveUnchangedSource = PreserveUnchangedSource
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("DocBook");
        if (Progress != null) throw new ArgumentException("DocBook saves report no progress, so Progress must stay null.", nameof(Progress));
    }

    /// <summary>The validated copy one save works on.</summary>
    internal static DocBookSaveOptions Snapshot(DocBookSaveOptions? options) {
        DocBookSaveOptions copy = options?.Clone() ?? new DocBookSaveOptions();
        copy.Validate();
        return copy;
    }
}

/// <summary>Controls bounded common-structure validation diagnostics.</summary>
[PowerForge.Fluent.Fluent]
public sealed class DocBookValidationOptions {
    /// <summary>Maximum detailed diagnostics retained for each diagnostic code before one summary is emitted. Defaults to 100.</summary>
    public int MaxDetailedDiagnosticsPerCode { get; set; } = 100;

    internal void Validate() {
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxDetailedDiagnosticsPerCode, 1);
    }
}

/// <summary>Controls bounded conversions between DocBook and the shared document model.</summary>
/// <remarks>
/// Used by <see cref="DocBookDocument.ToOfficeDocumentModel(DocBookConversionOptions?, CancellationToken)"/> and
/// <see cref="DocBookDocumentModelExtensions.ToDocBook(OfficeDocumentModel, DocBookConversionOptions?, CancellationToken)"/>.
/// <see cref="OfficeOutputOptions.OnReport"/> receives a <see cref="DocBookConversionReport"/>; <see cref="OfficeOutputOptions.LossPolicy"/>
/// <see cref="OfficeLossPolicy.Fail"/> refuses a conversion that reports loss.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class DocBookConversionOptions : OfficeOutputOptions {
    /// <summary>Source path recorded on the shared model by <see cref="DocBookDocument.ToOfficeDocumentModel(DocBookConversionOptions?, CancellationToken)"/>.</summary>
    public string? SourcePath { get; set; }
    /// <summary>Document kind created from the shared model. Null infers it from the model's DocBook metadata, or creates an article.</summary>
    public DocBookDocumentKind? Kind { get; set; }
    /// <summary>DocBook profile created from the shared model. Null infers it from the model's DocBook metadata, or uses DocBook 5.2.</summary>
    public DocBookProfile? Profile { get; set; }
    /// <summary>Maximum shared-model structure depth produced or accepted by conversion. Defaults to 256.</summary>
    public int MaxStructureDepth { get; set; } = 256;
    /// <summary>Maximum shared-model structure nodes produced or accepted by conversion. Defaults to 250,000.</summary>
    public int MaxStructureNodes { get; set; } = 250_000;
    /// <summary>Maximum aggregate text characters materialized across the shared-model projection. Defaults to 32,000,000.</summary>
    public long MaxTotalTextCharacters { get; set; } = 32_000_000L;
    /// <summary>Maximum columns materialized for one shared flat-table projection. Defaults to 1,024.</summary>
    public int MaxTableColumns { get; set; } = 1_024;
    /// <summary>Maximum header rows and body rows inspected for one shared flat-table projection. Defaults to 100,000 of each.</summary>
    public int MaxTableRows { get; set; } = 100_000;
    /// <summary>Maximum aggregate column-label and rectangular row-cell slots materialized across the shared flat-table projection. Also bounds each table independently. Defaults to 1,000,000.</summary>
    public int MaxTableCells { get; set; } = 1_000_000;
    /// <summary>Maximum detailed diagnostics retained for each diagnostic code before one summary is emitted. Defaults to 100.</summary>
    public int MaxDetailedDiagnosticsPerCode { get; set; } = 100;

    /// <summary>Creates an independent copy of these options.</summary>
    public DocBookConversionOptions Clone() => (DocBookConversionOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new DocBookConversionOptions {
            SourcePath = SourcePath, Kind = Kind, Profile = Profile, MaxStructureDepth = MaxStructureDepth, MaxStructureNodes = MaxStructureNodes,
            MaxTotalTextCharacters = MaxTotalTextCharacters, MaxTableColumns = MaxTableColumns, MaxTableRows = MaxTableRows,
            MaxTableCells = MaxTableCells, MaxDetailedDiagnosticsPerCode = MaxDetailedDiagnosticsPerCode
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("DocBook");
        if (Kind.HasValue && !Enum.IsDefined(typeof(DocBookDocumentKind), Kind.Value)) throw new ArgumentOutOfRangeException(nameof(Kind));
        if (Profile.HasValue && !Enum.IsDefined(typeof(DocBookProfile), Profile.Value)) throw new ArgumentOutOfRangeException(nameof(Profile));
        if (MaxStructureDepth < 1 || MaxStructureDepth > OfficeDocumentModelStructureTraversal.MaximumSupportedDepth)
            throw new ArgumentOutOfRangeException(nameof(MaxStructureDepth));
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxStructureNodes, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxTotalTextCharacters, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxTableColumns, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxTableRows, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxTableCells, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxDetailedDiagnosticsPerCode, 1);
    }
}

/// <summary>Stable validation or conversion diagnostic.</summary>
public sealed class DocBookDiagnostic : IOfficeDiagnostic {
    /// <summary>Machine-readable code.</summary>
    public string Code { get; }
    /// <summary>Severity.</summary>
    public OfficeDiagnosticSeverity Severity { get; }
    /// <summary>Message.</summary>
    public string Message { get; }
    /// <summary>Best-effort element path.</summary>
    public string? Path { get; }
    /// <summary>Exact fidelity-loss category represented by this diagnostic.</summary>
    public OfficeConversionLossKind LossKind { get; }
    /// <summary>Creates a diagnostic.</summary>
    public DocBookDiagnostic(string code, OfficeDiagnosticSeverity severity, string message, string? path = null) {
        Code = code ?? throw new ArgumentNullException(nameof(code)); Severity = severity;
        Message = message ?? throw new ArgumentNullException(nameof(message)); Path = path;
        LossKind = ResolveLossKind(code, severity);
    }

    /// <summary>Creates a diagnostic with an explicit fidelity-loss category.</summary>
    public DocBookDiagnostic(
        string code,
        OfficeDiagnosticSeverity severity,
        string message,
        string? path,
        OfficeConversionLossKind lossKind)
        : this(code, severity, message, path) => LossKind =
            severity == OfficeDiagnosticSeverity.Error && lossKind == OfficeConversionLossKind.None
                ? OfficeConversionLossKind.Failure
                : lossKind;

    private static OfficeConversionLossKind ResolveLossKind(
        string code,
        OfficeDiagnosticSeverity severity) {
        if (severity == OfficeDiagnosticSeverity.Information) return OfficeConversionLossKind.None;
        if (severity == OfficeDiagnosticSeverity.Error) return OfficeConversionLossKind.Failure;
        return code switch {
            "DB102" or "DB105" or "DB106" or "DB110" or "DB116" or "DB117" or "DB118" or
            "DB120" or "DB121" or "DB123" or "DB124" or "DB125" or "DB126" =>
                OfficeConversionLossKind.Omission,
            _ => OfficeConversionLossKind.Approximation
        };
    }
}

/// <summary>Scope of validation actually performed.</summary>
public enum DocBookValidationScope {
    /// <summary>The bounded OfficeIMO common-structure profile, not a complete external DTD/RNG/Schematron run.</summary>
    OfficeIMOCommonStructure
}

/// <summary>Result of bounded DocBook validation.</summary>
public sealed class DocBookValidationResult {
    /// <summary>Exact schema/profile identifiers selected for the document.</summary>
    public DocBookSchemaProfile SchemaProfile { get; }
    /// <summary>Validation scope. This product does not claim full vocabulary-extension validation.</summary>
    public DocBookValidationScope Scope => DocBookValidationScope.OfficeIMOCommonStructure;
    /// <summary>Always false: callers wanting official schema validation must run the exposed DTD or RNG/Schematron artifacts.</summary>
    public bool IsOfficialSchemaValidated => false;
    /// <summary>True when the supported common structure has no errors.</summary>
    public bool IsValid { get; }
    /// <summary>Deterministic diagnostics.</summary>
    public IReadOnlyList<DocBookDiagnostic> Diagnostics { get; }

    internal DocBookValidationResult(DocBookSchemaProfile profile, IReadOnlyList<DocBookDiagnostic> diagnostics) {
        SchemaProfile = profile; Diagnostics = diagnostics;
        IsValid = !System.Linq.Enumerable.Any(diagnostics, d => d.Severity == OfficeDiagnosticSeverity.Error);
    }
}

/// <summary>Deterministic loss report of a conversion between DocBook and the shared document model.</summary>
public sealed class DocBookConversionReport : OfficeConversionReport {
    /// <summary>Conversion diagnostics.</summary>
    public IReadOnlyList<DocBookDiagnostic> NativeDiagnostics { get; }
    /// <inheritdoc />
    protected override IReadOnlyList<global::OfficeIMO.OfficeDiagnostic> GetDiagnostics() => FidelityDiagnostics;
    private IReadOnlyList<global::OfficeIMO.OfficeDiagnostic> FidelityDiagnostics { get; }
    /// <inheritdoc />
    public override bool HasLoss { get; }
    internal DocBookConversionReport(IReadOnlyList<DocBookDiagnostic> diagnostics) {
        NativeDiagnostics = diagnostics;
        FidelityDiagnostics = Array.AsReadOnly(System.Linq.Enumerable.Select(diagnostics, diagnostic =>
            new global::OfficeIMO.OfficeDiagnostic(
                diagnostic.Code,
                diagnostic.LossKind == global::OfficeIMO.OfficeConversionLossKind.None ? global::OfficeIMO.OfficeDiagnosticSeverity.Information : global::OfficeIMO.OfficeDiagnosticSeverity.Warning,
                diagnostic.Message,
                diagnostic.Path,
                "OfficeIMO.DocBook",
                diagnostic.LossKind)).ToArray());
        HasLoss = System.Linq.Enumerable.Any(FidelityDiagnostics, d => d.LossKind != OfficeConversionLossKind.None);
    }
    /// <inheritdoc />
    protected override OfficeConversionException CreateLossException() => new OfficeConversionException("The DocBook conversion reported loss. Inspect NativeDiagnostics for details.", this);
}
