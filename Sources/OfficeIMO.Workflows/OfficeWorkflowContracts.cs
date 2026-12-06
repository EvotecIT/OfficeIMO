using OfficeIMO.Internal;
using System.Collections.ObjectModel;

namespace OfficeIMO.Workflows;

/// <summary>Operations supported by the local workflow runner.</summary>
public enum OfficeWorkflowOperation {
    /// <summary>Convert one supported document format to another.</summary>
    Convert,
    /// <summary>Inspect a PDF and return a health snapshot.</summary>
    Inspect,
    /// <summary>Compare two PDFs structurally and with the managed OfficeIMO renderer.</summary>
    Compare,
    /// <summary>Apply deterministic lossless PDF optimization.</summary>
    Optimize,
    /// <summary>Assess whether recovered PDF defects can be persisted as a verified repair artifact.</summary>
    RepairPlan,
    /// <summary>Create a verified normalized artifact from explicitly recovered PDF defects.</summary>
    Repair,
    /// <summary>Remove forbidden active content and embedded payloads from a PDF.</summary>
    Sanitize,
    /// <summary>Extract an ordered selection of PDF pages into a separate PDF.</summary>
    ExtractPages,
    /// <summary>Create a separate PDF with new or replacement password protection.</summary>
    ProtectPdf,
    /// <summary>Create a separate unencrypted PDF after owner authorization.</summary>
    RemovePdfProtection,
    /// <summary>Create a separate PDF with a cryptographically verified certificate signature.</summary>
    SignPdf,
    /// <summary>Create an explicitly reviewed raster PDF from prepared scan pages.</summary>
    ScanCleanup,
    /// <summary>Analyze Word embedded-image candidates without publishing an artifact.</summary>
    AnalyzeWordImages,
    /// <summary>Optimize embedded Word media and publish a separate Word or PDF copy.</summary>
    OptimizeWordImages,
    /// <summary>Create a separate PDF/A copy, or report every reason the source cannot be converted without changing its content.</summary>
    ConvertToPdfA
}

/// <summary>Terminal state of one workflow request.</summary>
public enum OfficeWorkflowStatus {
    /// <summary>The request completed and any requested artifact was published.</summary>
    Completed,
    /// <summary>The request was cancelled cooperatively and no staged artifact was published.</summary>
    Cancelled,
    /// <summary>The request failed and no staged artifact was published.</summary>
    Failed,
    /// <summary>A provider write began but its final contents could not be verified. Check the destination before retrying.</summary>
    Unconfirmed
}

/// <summary>Stable category describing why a workflow did not complete.</summary>
public enum OfficeWorkflowFailureKind {
    /// <summary>The workflow completed or was cancelled without a failure.</summary>
    None,
    /// <summary>The request or one of its options was invalid.</summary>
    ValidationFailed,
    /// <summary>A requested input could not be found.</summary>
    InputNotFound,
    /// <summary>The input exists but is unsupported or structurally invalid.</summary>
    UnsupportedInput,
    /// <summary>The requested output could not be staged or published.</summary>
    OutputFailed,
    /// <summary>The workflow failed for another execution reason.</summary>
    OperationFailed
}

/// <summary>Severity of one structured workflow diagnostic.</summary>
public enum OfficeWorkflowDiagnosticSeverity {
    /// <summary>Informational evidence.</summary>
    Information,
    /// <summary>A fidelity limitation or review item.</summary>
    Warning,
    /// <summary>A failure that prevented completion.</summary>
    Error
}

/// <summary>One immutable structured workflow diagnostic.</summary>
public sealed class OfficeWorkflowDiagnostic {
    /// <summary>Creates a workflow diagnostic.</summary>
    public OfficeWorkflowDiagnostic(
        string code,
        string message,
        OfficeWorkflowDiagnosticSeverity severity = OfficeWorkflowDiagnosticSeverity.Information,
        string? stage = null,
        IReadOnlyDictionary<string, string>? details = null) {
        if ((code == null || string.IsNullOrWhiteSpace(code))) throw new ArgumentException("Diagnostic code cannot be empty.", nameof(code));
        if ((message == null || string.IsNullOrWhiteSpace(message))) throw new ArgumentException("Diagnostic message cannot be empty.", nameof(message));
        Code = code;
        Message = message;
        Severity = severity;
        Stage = stage;
        Details = new ReadOnlyDictionary<string, string>(
            (details ?? new Dictionary<string, string>()).ToDictionary(pair => pair.Key, pair => pair.Value, StringComparer.Ordinal));
    }

    /// <summary>Stable machine-readable code.</summary>
    public string Code { get; }
    /// <summary>Human-readable explanation.</summary>
    public string Message { get; }
    /// <summary>Diagnostic severity.</summary>
    public OfficeWorkflowDiagnosticSeverity Severity { get; }
    /// <summary>Workflow stage that produced the diagnostic.</summary>
    public string? Stage { get; }
    /// <summary>Additional machine-readable evidence.</summary>
    public IReadOnlyDictionary<string, string> Details { get; }
}

/// <summary>Progress update for one workflow request.</summary>
public sealed class OfficeWorkflowProgress {
    /// <summary>Creates a progress update.</summary>
    public OfficeWorkflowProgress(string requestId, string stage, string message, double fraction, double? overallFraction = null) {
        RequestId = requestId;
        Stage = stage;
        Message = message;
        Fraction = Math.Min(1D, Math.Max(0D, fraction));
        OverallFraction = Math.Min(1D, Math.Max(0D, overallFraction ?? fraction));
    }

    /// <summary>Caller-provided request identifier.</summary>
    public string RequestId { get; }
    /// <summary>Stable execution stage.</summary>
    public string Stage { get; }
    /// <summary>User-facing progress message.</summary>
    public string Message { get; }
    /// <summary>Normalized completion fraction.</summary>
    public double Fraction { get; }
    /// <summary>Normalized overall batch fraction, equal to <see cref="Fraction"/> for a single request.</summary>
    public double OverallFraction { get; }
}

/// <summary>One typed local workflow request.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OfficeWorkflowRequest {
    /// <summary>Caller-provided request identifier used by progress and batch results.</summary>
    public string Id { get; set; } = Guid.NewGuid().ToString("N");

    /// <summary>Requested operation.</summary>
    public OfficeWorkflowOperation Operation { get; set; }

    /// <summary>Primary input file.</summary>
    public required string InputPath { get; set; }

    /// <summary>Optional provider access for <see cref="InputPath"/>. The path remains the original location or absolute URI.</summary>
    public OfficeWorkflowStreamInput? InputStream { get; set; }

    /// <summary>Optional provider directory package for a registered conversion route. Mutually exclusive with InputStream; requires an explicit output.</summary>
    public OfficeWorkflowDirectoryPackageInput? InputDirectoryPackage { get; set; }

    /// <summary>Ordered one-based pages for ExtractPages, including intentional repeats. Limited to 100,000 entries.</summary>
    public int[]? PageNumbers { get; set; }

    /// <summary>Document-relative ordered selection for ExtractPages, resolved against the captured input. Cannot be combined with PageNumbers.</summary>
    public OfficeIMO.OfficePageSelector? PageSelector { get; set; }

    /// <summary>Maximum selected pages for ExtractPages, including repeats. Must be 1 through 100,000.</summary>
    public int MaximumExtractedPages { get; set; } = 100_000;

    /// <summary>Comparison input used by <see cref="OfficeWorkflowOperation.Compare"/>.</summary>
    public string? ComparisonPath { get; set; }

    /// <summary>Optional provider access for <see cref="ComparisonPath"/>.</summary>
    public OfficeWorkflowStreamInput? ComparisonStream { get; set; }

    /// <summary>Ordered expected-page scope for Compare; null selects the whole primary document.</summary>
    public OfficeIMO.OfficePageSelector? ComparisonExpectedPages { get; set; }
    /// <summary>Ordered actual-page scope for Compare; null selects the whole comparison document. Pages are paired by selection position.</summary>
    public OfficeIMO.OfficePageSelector? ComparisonActualPages { get; set; }

    /// <summary>Conversion route identifier from <see cref="OfficeWorkflowCatalog"/>.</summary>
    public string? ConversionRouteId { get; set; }

    /// <summary>Optional route-specific settings, independently copied and validated before asynchronous execution.</summary>
    public OfficeConversionOptions? ConversionOptions { get; set; }
    /// <summary>Adapter-owned conversion settings, validated and independently copied by the selected registration before execution.</summary>
    public IOfficeConversionSettings? RegisteredConversionSettings { get; set; }
    /// <summary>Explicit scan preparation and raster-output acknowledgement for ScanCleanup.</summary>
    public OfficeScanCleanupOptions? ScanCleanup { get; set; }

    /// <summary>Embedded-media settings for AnalyzeWordImages and OptimizeWordImages.</summary>
    public OfficeIMO.Word.WordImageOptimizationOptions? WordImageOptimization { get; set; }

    /// <summary>Requested output file. Inspect does not require one; compare emits HTML when one is supplied.</summary>
    public string? OutputPath { get; set; }

    /// <summary>Optional verified direct-write access for the original <see cref="OutputPath"/> provider location.</summary>
    public OfficeWorkflowStreamOutput? OutputStream { get; set; }

    /// <summary>Conflict behavior used when publishing an artifact.</summary>
    public OfficePublicationPolicy ConflictPolicy { get; set; } = OfficePublicationPolicy.Rename;

    /// <summary>Optional live application ownership check for final publication candidates.</summary>
    public IOfficePublicationGuard? PublicationGuard { get; set; }

    /// <summary>Cross-format output intent.</summary>
    public OfficeConversionProfile OutputProfile { get; set; } = OfficeConversionProfile.Faithful;

    /// <summary>Optional PDF password. It is used only while executing and is never copied to results or reports.</summary>
    public string? PdfPassword { get; set; }

    /// <summary>Optional primary PDF read settings, including resource limits, for PDF conversion. Independently copied before execution.</summary>
    public OfficeIMO.Pdf.PdfLoadOptions? InputPdfLoadOptions { get; set; }

    /// <summary>
    /// Optional password for the comparison PDF. When omitted, <see cref="PdfPassword"/> is reused.
    /// It is used only while executing and is never copied to results or reports.
    /// </summary>
    public string? ComparisonPdfPassword { get; set; }

    /// <summary>New password protection for ProtectPdf. Cloned before execution; credentials remain request-only.</summary>
    public OfficeIMO.Pdf.PdfStandardEncryptionOptions? OutputEncryption { get; set; }

    /// <summary>
    /// PDF/A conversion settings for ConvertToPdfA. When omitted, the library defaults apply. Copied before execution.
    /// An encrypted source needs its owner password in <see cref="PdfPassword"/>; the PDF/A copy is written without encryption.
    /// </summary>
    public OfficeIMO.Pdf.PdfAConversionOptions? PdfAConversion { get; set; }

    /// <summary>Current owner password for replacing or removing protection. Falls back to PdfPassword when omitted.</summary>
    public string? PdfOwnerPassword { get; set; }

    /// <summary>Runtime signer for SignPdf. The caller retains ownership and must keep it alive until execution completes.</summary>
    public OfficeIMO.Pdf.IPdfExternalSigner? OutputSigner { get; set; }

    /// <summary>Signature and appearance settings for SignPdf, copied before asynchronous execution.</summary>
    public OfficeIMO.Pdf.PdfExternalSignatureOptions? OutputSignatureOptions { get; set; }

    /// <summary>Required runtime cryptographic verifier for SignPdf. Chain trust is reported independently from signature math.</summary>
    public OfficeIMO.Pdf.IPdfSignatureCryptographyProvider? OutputSignatureValidator { get; set; }

    /// <summary>Shared request resource limits.</summary>
    public OfficeOperationLimits Limits { get; set; } = new();
}

/// <summary>Runs typed local OfficeIMO document workflows for desktop, command-line, and service hosts.</summary>
public interface IOfficeWorkflowRunner {
    /// <summary>Executable routes of this runner. Implementations with opt-in adapters override this view.</summary>
#if NET8_0_OR_GREATER
    IReadOnlyList<OfficeWorkflowRoute> ConversionRoutes => OfficeWorkflowCatalog.ExecutableRoutes;
#else
    IReadOnlyList<OfficeWorkflowRoute> ConversionRoutes { get; }
#endif

    /// <summary>Runs one workflow request.</summary>
    Task<OfficeWorkflowResult> RunAsync(
        OfficeWorkflowRequest request,
        IProgress<OfficeWorkflowProgress>? progress = null,
        CancellationToken cancellationToken = default);

    /// <summary>
    /// Snapshots and runs a bounded batch sequentially. Implementations reject more than
    /// <see cref="OfficeWorkflowRunner.MaximumBatchRequestCount"/> requests.
    /// </summary>
    Task<IReadOnlyList<OfficeWorkflowResult>> RunBatchAsync(
        IEnumerable<OfficeWorkflowRequest> requests,
        IProgress<OfficeWorkflowProgress>? progress = null,
        CancellationToken cancellationToken = default);


}

/// <summary>One supported conversion route projected from the canonical OfficeIMO capability catalog.</summary>
public sealed class OfficeWorkflowRoute {
    internal OfficeWorkflowRoute(OfficeConversionCapability capability, bool canExecute) {
        Id = capability.Id;
        Source = capability.Source;
        Target = capability.Target;
        SourceExtensions = Array.AsReadOnly(capability.SourceExtensions.ToArray());
        TargetExtension = capability.TargetExtension;
        Description = capability.Description;
        Fidelity = capability.Fidelity.ToString();
        SupportLevel = capability.SupportLevel.ToString();
        KnownLimitations = capability.KnownLimitations;
        Engine = capability.PackageId;
        Api = capability.Api;
        ResultContract = capability.ResultContract;
        InputKind = capability.InputKind;
        SupportEvidence = capability.SupportEvidence;
        TextFormatting = capability.TextFormatting;
        TextFormattingContract = capability.TextFormattingContract;
        BrowserAvailable = capability.BrowserAvailable;
        AgentDiscoverable = capability.AgentDiscoverable;
        RequiresImageCodec = capability.RequiresImageCodec;
        CanExecute = canExecute;
    }

    /// <summary>Stable route identifier.</summary>
    public string Id { get; }
    /// <summary>Source format label.</summary>
    public string Source { get; }
    /// <summary>Destination format label.</summary>
    public string Target { get; }
    /// <summary>Accepted source extensions.</summary>
    public IReadOnlyList<string> SourceExtensions { get; }
    /// <summary>Destination extension.</summary>
    public string TargetExtension { get; }
    /// <summary>Capability description.</summary>
    public string Description { get; }
    /// <summary>Fidelity contract kind.</summary>
    public string Fidelity { get; }
    /// <summary>Evidence-based support level.</summary>
    public string SupportLevel { get; }
    /// <summary>Known route limitations.</summary>
    public string KnownLimitations { get; }
    /// <summary>First-party package that owns conversion semantics.</summary>
    public string Engine { get; }
    /// <summary>Representative public API owned by the route package.</summary>
    public string Api { get; }
    /// <summary>Public result type returned by the representative API.</summary>
    public string ResultContract { get; }
    /// <summary>How the route accepts its source.</summary>
    public OfficeConversionInputKind InputKind { get; }
    /// <summary>Evidence supporting the assigned support level.</summary>
    public string SupportEvidence { get; }
    /// <summary>Text and font formatting fidelity classification.</summary>
    public OfficeConversionTextFormattingKind TextFormatting { get; }
    /// <summary>Explicit text and font formatting promise.</summary>
    public string TextFormattingContract { get; }
    /// <summary>Whether the route is available in the shipped browser converter.</summary>
    public bool BrowserAvailable { get; }
    /// <summary>Whether the route is advertised through agent discovery.</summary>
    public bool AgentDiscoverable { get; }
    /// <summary>Whether execution needs a raster codec explicitly registered by a .NET caller.</summary>
    public bool RequiresImageCodec { get; }
    /// <summary>Whether this local workflow package can execute the route directly.</summary>
    public bool CanExecute { get; }
    /// <summary>Whether the route accepts a source PDF page selection.</summary>
    public bool SupportsPageSelection => CanExecute && Id.StartsWith("pdf-", StringComparison.Ordinal);
    /// <summary>Whether the route can apply verified lossless PDF output compression.</summary>
    public bool SupportsPdfCompression => CanExecute && Id.EndsWith("-pdf", StringComparison.Ordinal);
    /// <summary>Whether the route can select the Reader projection in place of its styled renderer.</summary>
    public bool SupportsReaderTextProjection => CanExecute && Id is "email-pdf" or "epub-pdf";
    /// <summary>Output profiles honored by this local route.</summary>
    public IReadOnlyList<OfficeConversionProfile> SupportedOutputProfiles =>
        Id is "docx-pdf" or "xlsx-pdf" or "pptx-pdf" ? AllOutputProfiles : SupportsReaderTextProjection ? StyledAndTextOutputProfiles : FaithfulOutputProfile;
    // TextOnly selects the Reader projection for styled conversions that offer it.
    private static readonly IReadOnlyList<OfficeConversionProfile> StyledAndTextOutputProfiles =
        Array.AsReadOnly(new[] { OfficeConversionProfile.Faithful, OfficeConversionProfile.TextOnly });
    private static readonly IReadOnlyList<OfficeConversionProfile> AllOutputProfiles = Array.AsReadOnly(EnumCompat.GetValues<OfficeConversionProfile>());
    private static readonly IReadOnlyList<OfficeConversionProfile> FaithfulOutputProfile = Array.AsReadOnly(new[] { OfficeConversionProfile.Faithful });
    /// <summary>User-facing route label.</summary>
    public string Label => Source + " to " + Target;
}

/// <summary>Canonical desktop/service conversion route view.</summary>
public static class OfficeWorkflowCatalog {
    private static readonly IReadOnlyList<OfficeWorkflowRoute> AllRoutesValue = Array.AsReadOnly(
        OfficeConversionCapabilityCatalog.All
            .Select(capability => new OfficeWorkflowRoute(capability, capability.HostExecutable))
            .OrderBy(route => route.Source, StringComparer.Ordinal)
            .ThenBy(route => route.Target, StringComparer.Ordinal)
            .ToArray());

    private static readonly IReadOnlyList<OfficeWorkflowRoute> ExecutableRoutesValue = Array.AsReadOnly(
        AllRoutesValue.Where(static route => route.CanExecute).ToArray());

    /// <summary>All first-party conversion routes from the canonical capability catalog.</summary>
    public static IReadOnlyList<OfficeWorkflowRoute> Routes => AllRoutesValue;

    /// <summary>Routes this local workflow package can execute directly.</summary>
    public static IReadOnlyList<OfficeWorkflowRoute> ExecutableRoutes => ExecutableRoutesValue;

    /// <summary>Finds a catalog route by stable identifier.</summary>
    public static OfficeWorkflowRoute? Find(string? id) =>
        AllRoutesValue.FirstOrDefault(route => string.Equals(route.Id, id, StringComparison.OrdinalIgnoreCase));

    /// <summary>Finds a locally executable route by stable identifier.</summary>
    public static OfficeWorkflowRoute? FindExecutable(string? id) =>
        ExecutableRoutesValue.FirstOrDefault(route => string.Equals(route.Id, id, StringComparison.OrdinalIgnoreCase));

    /// <summary>Finds the unique catalog route matching source and target extensions.</summary>
    public static OfficeWorkflowRoute? Find(string sourceExtension, string targetExtension, bool executableOnly = false) {
        return Find(sourceExtension, targetExtension, executableOnly ? ExecutableRoutesValue : AllRoutesValue);
    }

    /// <summary>Applies canonical extension selection to the executable routes captured from one runner.</summary>
    public static OfficeWorkflowRoute? Find(string sourceExtension, string targetExtension, IReadOnlyList<OfficeWorkflowRoute> routes) {
        string source = NormalizeExtension(sourceExtension);
        string target = NormalizeExtension(targetExtension);
        string? preferred = OfficeConversionCapabilityCatalog.PreferredRouteId(source, target);
        if (preferred != null && routes.FirstOrDefault(route => route.Id == preferred && route.SourceExtensions.Contains(source, StringComparer.OrdinalIgnoreCase)) is { } defaultRoute)
            return defaultRoute;
        OfficeWorkflowRoute? match = null;
        foreach (OfficeWorkflowRoute route in routes) {
            if (!route.SourceExtensions.Contains(source, StringComparer.OrdinalIgnoreCase) ||
                !string.Equals(route.TargetExtension, target, StringComparison.OrdinalIgnoreCase)) {
                continue;
            }

            // Some text-oriented routes intentionally share .txt. Ambiguous extension pairs
            // require an explicit route id instead of selecting a format by catalog order.
            if (match != null) return null;
            match = route;
        }

        return match;
    }

    private static string NormalizeExtension(string extension) {
        if ((extension == null || string.IsNullOrWhiteSpace(extension))) throw new ArgumentException("Extension cannot be empty.", nameof(extension));
        string value = extension.Trim();
        return (value.StartsWith(".", StringComparison.Ordinal) ? value : "." + value).ToLowerInvariant();
    }
}
