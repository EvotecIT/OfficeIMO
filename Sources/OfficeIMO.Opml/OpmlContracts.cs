using OfficeIMO.Core;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Opml;

/// <summary>OPML revisions supported for creation and canonical writing.</summary>
public enum OpmlVersion {
    /// <summary>OPML 1.0. A declared 1.1 document is read using this profile.</summary>
    Opml10,
    /// <summary>OPML 2.0.</summary>
    Opml20
}

/// <summary>The OPML version for <see cref="OpmlDocument.Create(OpmlCreateOptions?)"/>.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OpmlCreateOptions {
    /// <summary>The declared OPML version. Defaults to <see cref="OpmlVersion.Opml20"/>.</summary>
    public OpmlVersion Version { get; set; } = OpmlVersion.Opml20;
}

/// <summary>Controls parsing resource limits.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OpmlLoadOptions {
    /// <summary>Receives the report once when a load completes, including when there are no diagnostics.</summary>
    public Action<OfficeConversionReport>? OnReport { get; set; }

    /// <summary>Maximum encoded input size. Defaults to 16 MiB.</summary>
    public long MaxInputBytes { get; set; } = 16L * 1024L * 1024L;
    /// <summary>Maximum XML character count. Defaults to 16 million.</summary>
    public long MaxXmlCharacters { get; set; } = 16_000_000L;
    /// <summary>Maximum XML element depth.</summary>
    public int MaxDepth { get; set; } = 128;
    /// <summary>Maximum total number of XML elements, including extension elements.</summary>
    public int MaxElements { get; set; } = 250_000;
    /// <summary>Maximum number of outline elements, enforced while parsing before XML materialization.</summary>
    public int MaxOutlines { get; set; } = 100_000;
    /// <summary>Maximum total number of XML attributes.</summary>
    public int MaxAttributes { get; set; } = 500_000;

    internal void Validate() {
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxInputBytes, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxXmlCharacters, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxDepth, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxElements, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxOutlines, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxAttributes, 1);
    }
}

/// <summary>Controls OPML serialization.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.LossPolicy"/> defaults to <see cref="OfficeLossPolicy.Fail"/>, as on every save.
/// <see cref="OfficeOutputOptions.FileConflict"/> applies to path saves and <see cref="OfficeOutputOptions.MaxOutputBytes"/> limits the encoded output.
/// OPML saves format no culture-dependent values and report no progress, so <see cref="OfficeOutputOptions.Culture"/> and <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class OpmlSaveOptions : OfficeOutputOptions {
    /// <summary>Creates save options with the defaults.</summary>
    public OpmlSaveOptions() {
        LossPolicy = OfficeLossPolicy.Fail;
    }

    /// <summary>Pretty-prints changed XML. Defaults to true.</summary>
    public bool Indent { get; set; } = true;

    /// <summary>Emits an unchanged parsed document byte-for-byte. Defaults to true.</summary>
    public bool PreserveUnchangedSource { get; set; } = true;

    /// <summary>Creates an independent copy.</summary>
    public OpmlSaveOptions Clone() => (OpmlSaveOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new OpmlSaveOptions {
            Indent = Indent,
            PreserveUnchangedSource = PreserveUnchangedSource
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("OPML");
        if (Progress != null) throw new ArgumentException("OPML saves report no progress, so Progress must stay null.", nameof(Progress));
    }

    /// <summary>The validated copy one save works on.</summary>
    internal static OpmlSaveOptions Snapshot(OpmlSaveOptions? options) {
        OpmlSaveOptions copy = options?.Clone() ?? new OpmlSaveOptions();
        copy.Validate();
        return copy;
    }
}

/// <summary>Controls bounded OPML validation diagnostics.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OpmlValidationOptions {
    /// <summary>Maximum detailed diagnostics retained for each diagnostic code before one summary is emitted. Defaults to 100.</summary>
    public int MaxDetailedDiagnosticsPerCode { get; set; } = 100;
    /// <summary>Checks that standard web addresses are absolute HTTP(S) URLs and outline flags are true or false. Defaults to false.</summary>
    public bool ValidateWebAddressesAndFlags { get; set; }

    internal void Validate() {
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxDetailedDiagnosticsPerCode, 1);
    }
}

/// <summary>Controls bounded OPML shared-model conversion diagnostics.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OpmlConversionOptions : OfficeOutputOptions {
    /// <summary>Source path recorded on the shared model by <see cref="OpmlDocument.ToOfficeDocumentModel(OpmlConversionOptions?, CancellationToken)"/>.</summary>
    public string? SourcePath { get; set; }
    /// <summary>OPML version created from the shared model. Null infers it from the model's OPML metadata, or uses OPML 2.0.</summary>
    public OpmlVersion? Version { get; set; }
    /// <summary>Maximum shared-model structure depth produced or accepted by conversion. Defaults to 128 and cannot exceed 256.</summary>
    public int MaxStructureDepth { get; set; } = 128;
    /// <summary>Maximum outline nodes produced or accepted by conversion, including outlines from flat blocks and links. Defaults to 100,000.</summary>
    public int MaxStructureNodes { get; set; } = 100_000;
    /// <summary>Maximum detailed diagnostics retained for each diagnostic code before one summary is emitted. Defaults to 100.</summary>
    public int MaxDetailedDiagnosticsPerCode { get; set; } = 100;

    /// <summary>Creates an independent copy of these options.</summary>
    public OpmlConversionOptions Clone() => (OpmlConversionOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new OpmlConversionOptions {
            SourcePath = SourcePath, Version = Version, MaxStructureDepth = MaxStructureDepth, MaxStructureNodes = MaxStructureNodes,
            MaxDetailedDiagnosticsPerCode = MaxDetailedDiagnosticsPerCode
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("OPML");
        if (Version.HasValue && !Enum.IsDefined(typeof(OpmlVersion), Version.Value)) throw new ArgumentOutOfRangeException(nameof(Version));
        if (MaxStructureDepth < 1 || MaxStructureDepth > OfficeDocumentModelStructureTraversal.MaximumSupportedDepth)
            throw new ArgumentOutOfRangeException(nameof(MaxStructureDepth));
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxStructureNodes, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxDetailedDiagnosticsPerCode, 1);
    }
}

/// <summary>A stable OPML validation or conversion diagnostic.</summary>
public sealed class OpmlDiagnostic : IOfficeDiagnostic {
    /// <summary>Machine-readable code.</summary>
    public string Code { get; }
    /// <summary>Severity.</summary>
    public OfficeDiagnosticSeverity Severity { get; }
    /// <summary>Human-readable message.</summary>
    public string Message { get; }
    /// <summary>Best-effort element path.</summary>
    public string? Path { get; }
    /// <summary>Exact fidelity-loss category represented by this diagnostic.</summary>
    public OfficeConversionLossKind LossKind { get; }

    /// <summary>Creates a diagnostic.</summary>
    public OpmlDiagnostic(string code, OfficeDiagnosticSeverity severity, string message, string? path = null) {
        Code = code ?? throw new ArgumentNullException(nameof(code));
        Severity = severity;
        Message = message ?? throw new ArgumentNullException(nameof(message));
        Path = path;
        LossKind = ResolveLossKind(code, severity);
    }

    /// <summary>Creates a diagnostic with an explicit fidelity-loss category.</summary>
    public OpmlDiagnostic(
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
            "OPML100" or "OPML102" or "OPML106" or "OPML108" or "OPML109" or "OPML110" or
            "OPML200" or "OPML201" or "OPML202" or "OPML203" or "OPML204" or "OPML205" or
            "OPML206" or "OPML207" or "OPML208" or "OPML209" => OfficeConversionLossKind.Omission,
            _ => OfficeConversionLossKind.Approximation
        };
    }
}

/// <summary>Result of OPML profile validation.</summary>
public sealed class OpmlValidationResult {
    /// <summary>Effective profile used for validation.</summary>
    public OpmlVersion Profile { get; }
    /// <summary>Diagnostics in deterministic document order.</summary>
    public IReadOnlyList<OpmlDiagnostic> Diagnostics { get; }
    /// <summary>True when no error diagnostic was emitted.</summary>
    public bool IsValid { get; }

    internal OpmlValidationResult(OpmlVersion profile, IReadOnlyList<OpmlDiagnostic> diagnostics) {
        Profile = profile;
        Diagnostics = diagnostics;
        IsValid = !System.Linq.Enumerable.Any(diagnostics, d => d.Severity == OfficeDiagnosticSeverity.Error);
    }
}

/// <summary>Deterministic loss report of a conversion between OPML and the shared document model.</summary>
public sealed class OpmlConversionReport : OfficeConversionReport {
    /// <summary>Conversion diagnostics.</summary>
    public IReadOnlyList<OpmlDiagnostic> NativeDiagnostics { get; }
    /// <inheritdoc />
    protected override IReadOnlyList<global::OfficeIMO.OfficeDiagnostic> GetDiagnostics() => FidelityDiagnostics;
    private IReadOnlyList<global::OfficeIMO.OfficeDiagnostic> FidelityDiagnostics { get; }
    /// <inheritdoc />
    public override bool HasLoss { get; }

    internal OpmlConversionReport(IReadOnlyList<OpmlDiagnostic> diagnostics) {
        NativeDiagnostics = diagnostics;
        FidelityDiagnostics = Array.AsReadOnly(System.Linq.Enumerable.Select(diagnostics, diagnostic =>
            new global::OfficeIMO.OfficeDiagnostic(
                diagnostic.Code,
                diagnostic.LossKind == global::OfficeIMO.OfficeConversionLossKind.None ? global::OfficeIMO.OfficeDiagnosticSeverity.Information : global::OfficeIMO.OfficeDiagnosticSeverity.Warning,
                diagnostic.Message,
                diagnostic.Path,
                "OfficeIMO.Opml",
                diagnostic.LossKind)).ToArray());
        HasLoss = System.Linq.Enumerable.Any(FidelityDiagnostics, d => d.LossKind != OfficeConversionLossKind.None);
    }

    /// <inheritdoc />
    protected override OfficeConversionException CreateLossException() => new OfficeConversionException("The OPML conversion reported loss. Inspect NativeDiagnostics for details.", this);
}
