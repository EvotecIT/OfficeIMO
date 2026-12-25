using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using OfficeIMO.Provenance;

namespace OfficeIMO.ContentSafety;

/// <summary>Shared bounded collector used by format-owned content-safety adapters.</summary>
internal sealed class OfficeContentSafetyBuilder {
    private readonly string _format;
    private readonly OfficeContentSafetyOptions _options;
    private readonly OfficeContentInstructionBudget _instructionBudget;
    private readonly OfficeContentInstructionBudget _readTextBudget = new OfficeContentInstructionBudget();
    private readonly List<OfficeContentSafetyFinding> _findings = new List<OfficeContentSafetyFinding>();
    private readonly List<OfficeTextIntegrityFinding> _textIntegrity = new List<OfficeTextIntegrityFinding>();
    private readonly List<string> _diagnostics = new List<string>();
    private int _characters;
    internal CancellationToken CancellationToken { get; }

    /// <summary>Creates a bounded collector for one format adapter.</summary>
    public OfficeContentSafetyBuilder(string format, OfficeContentSafetyOptions? options = null) : this(format, options, CancellationToken.None) { }

    /// <summary>Creates a collector that observes cancellation while charging text and collecting findings.</summary>
    public OfficeContentSafetyBuilder(string format, OfficeContentSafetyOptions? options, CancellationToken cancellationToken) {
        CancellationToken = cancellationToken;
        cancellationToken.ThrowIfCancellationRequested();
        ArgumentException.ThrowIfNullOrWhiteSpace(format);
        _format = format.Trim();
        _options = options ?? new OfficeContentSafetyOptions();
        _options.Validate();
        _instructionBudget = _options.InstructionBudget ?? new OfficeContentInstructionBudget();
    }

    /// <summary>Gets the validated inspection options.</summary>
    public OfficeContentSafetyOptions Options => _options;

    /// <summary>Adds exact format evidence and automatically evaluates Unicode and instruction-like content.</summary>
    /// <param name="kind">Mechanism that conceals the text.</param>
    /// <param name="risk">Risk of the finding without instruction-like content.</param>
    /// <param name="location">Location in the source.</param>
    /// <param name="evidence">Reason why the text counts as concealed.</param>
    /// <param name="text">Exact text payload.</param>
    /// <param name="cleanupCapability">What the adapter can remove.</param>
    /// <param name="inspectTextIntegrityEvidence">Whether to look for non-printing characters as well.</param>
    /// <param name="readText">The text with the line breaks a reader sees, when the source keeps them outside of its text.</param>
    public OfficeContentSafetyFinding Add(
        OfficeContentConcealmentKind kind,
        OfficeContentSafetyRisk risk,
        string location,
        string evidence,
        string? text,
        OfficeContentCleanupCapability cleanupCapability = OfficeContentCleanupCapability.ReportOnly,
        bool inspectTextIntegrityEvidence = true,
        string? readText = null) {
        text = ValidateFindingArguments(location, evidence, text);
        EnsureCanCharge(text.Length);
        EnsureFindingCapacity();
        OfficeContentInstructionAnalysis? analysis = _options.DetectInstructionLikeText
            ? Analyze(text, readText) : null;
        if (analysis?.IsComplete == false && !_diagnostics.Contains("CONTENT_INSTRUCTION_SCAN_INCOMPLETE"))
            AddDiagnostic("CONTENT_INSTRUCTION_SCAN_INCOMPLETE");
        IReadOnlyList<string> instructionSignals = analysis?.Signals ?? Array.Empty<string>();
        return AddCore(
            kind,
            risk,
            location,
            evidence,
            text,
            instructionSignals,
            cleanupCapability,
            inspectTextIntegrityEvidence,
            readText);
    }

    // A program can join the lines that a reader sees apart, so the signals of both texts count.
    private OfficeContentInstructionAnalysis Analyze(string text, string? readText) {
        OfficeContentInstructionAnalysis exact = OfficeContentInstructionDetector.Analyze(text, _options.MaxCharacters, _instructionBudget);
        if (readText == null || readText == text) return exact;
        // The added line breaks are not part of the source, so they do not count towards its limit.
        int maximum = (int)Math.Min(int.MaxValue, (long)_options.MaxCharacters + readText.Length - text.Length);
        // A budget of its own, so that reading the lines never leaves less for the exact text of a later finding.
        OfficeContentInstructionAnalysis lines = OfficeContentInstructionDetector.Analyze(readText, maximum, _readTextBudget);
        return new OfficeContentInstructionAnalysis(
            exact.Signals.Union(lines.Signals, StringComparer.Ordinal).ToArray(), exact.IsComplete && lines.IsComplete);
    }

    internal OfficeContentSafetyFinding AddWithInstructionSignals(
        OfficeContentConcealmentKind kind,
        OfficeContentSafetyRisk risk,
        string location,
        string evidence,
        string? text,
        IReadOnlyList<string> instructionSignals,
        OfficeContentCleanupCapability cleanupCapability = OfficeContentCleanupCapability.ReportOnly,
        bool inspectTextIntegrityEvidence = true) {
        ArgumentNullException.ThrowIfNull(instructionSignals);
        return AddCore(
            kind,
            risk,
            location,
            evidence,
            text,
            _options.DetectInstructionLikeText ? instructionSignals : Array.Empty<string>(),
            cleanupCapability,
            inspectTextIntegrityEvidence);
    }

    private const int MaxInspectedTextCharacters = 16384;

    private OfficeContentSafetyFinding AddCore(
        OfficeContentConcealmentKind kind,
        OfficeContentSafetyRisk risk,
        string location,
        string evidence,
        string? text,
        IReadOnlyList<string> instructionSignals,
        OfficeContentCleanupCapability cleanupCapability,
        bool inspectTextIntegrityEvidence,
        string? readText = null) {
        text = ValidateFindingArguments(location, evidence, text);
        Charge(text.Length);
        EnsureFindingCapacity();

        bool instructionLike = instructionSignals.Count > 0;
        if (instructionLike) risk = OfficeContentSafetyRisk.PotentiallyDangerous;
        string contentHash = Hash(text);
        string id = Hash(_format + "\n" + location + "\n" + kind + "\n" + contentHash).Substring(0, 32);
        var finding = new OfficeContentSafetyFinding(
            id,
            _format,
            kind,
            risk,
            location,
            evidence,
            Preview(text, _options.MaxPreviewCharacters),
            text.Length,
            contentHash,
            instructionLike,
            instructionSignals,
            cleanupCapability);
        if (text.Length <= MaxInspectedTextCharacters) {
            finding.InspectedText = text;
            finding.InspectedReadText = readText;
        }
        _findings.Add(finding);

        if (inspectTextIntegrityEvidence) InspectTextIntegrity(location, text, OfficeContentCleanupCapability.ReportOnly);
        return finding;
    }

    /// <summary>Inspects a visible text surface and returns selectable exact Unicode findings.</summary>
    public IReadOnlyList<OfficeContentSafetyFinding> InspectVisibleText(
        string location,
        string? text,
        OfficeContentCleanupCapability cleanupCapability = OfficeContentCleanupCapability.ReportOnly) {
        ArgumentException.ThrowIfNullOrWhiteSpace(location);
        text ??= string.Empty;
        Charge(text.Length);
        return InspectTextIntegrity(location, text, cleanupCapability);
    }

    /// <summary>Inspects an exact native text segment already charged by an owning concealment finding.</summary>
    internal IReadOnlyList<OfficeContentSafetyFinding> InspectChargedTextIntegrity(
        string location,
        string? text,
        OfficeContentCleanupCapability cleanupCapability) {
        ArgumentException.ThrowIfNullOrWhiteSpace(location);
        return InspectTextIntegrity(location, text ?? string.Empty, cleanupCapability);
    }

    private IReadOnlyList<OfficeContentSafetyFinding> InspectTextIntegrity(
        string location,
        string text,
        OfficeContentCleanupCapability cleanupCapability) {
        if (!_options.IncludeTextIntegrityEvidence || text.Length == 0) return Array.Empty<OfficeContentSafetyFinding>();
        int remaining = RemainingFindingCapacity();
        OfficeTextIntegrityReport unicode;
        try {
            unicode = OfficeTextIntegrityInspector.Inspect(text, new OfficeTextIntegrityOptions {
                MaxCharacters = Math.Max(1, text.Length),
                MaxFindings = Math.Max(1, remaining),
                IncludeTypographicSpaces = _options.TextIntegrityOptions?.IncludeTypographicSpaces ?? true,
                IncludeVariationSelectors = _options.TextIntegrityOptions?.IncludeVariationSelectors ?? true,
                IgnoreLeadingByteOrderMark = _options.TextIntegrityOptions?.IgnoreLeadingByteOrderMark ?? true
            }, location, CancellationToken);
        } catch (OfficeLimitExceededException limit) when (limit.Owner == "text-integrity" && limit.LimitName == nameof(OfficeTextIntegrityOptions.MaxFindings)) {
            throw OfficeInspectionLimit.Exceeded("content-safety", nameof(OfficeContentSafetyOptions.MaxFindings), _options.MaxFindings, limit);
        }
        if (remaining <= 0 && unicode.Findings.Count > 0) {
            throw OfficeInspectionLimit.Exceeded("content-safety", nameof(OfficeContentSafetyOptions.MaxFindings), _options.MaxFindings);
        }
        _textIntegrity.AddRange(unicode.Findings);
        var contentFindings = new List<OfficeContentSafetyFinding>(unicode.Findings.Count);
        foreach (OfficeTextIntegrityFinding item in unicode.Findings) {
            EnsureFindingCapacity();
            string exact = text.Substring(item.TextOffset, item.TextLength);
            string contentHash = Hash(exact);
            OfficeContentSafetyRisk risk = item.Risk == OfficeTextIntegrityRisk.PotentiallyDangerous
                ? OfficeContentSafetyRisk.PotentiallyDangerous
                : item.Risk == OfficeTextIntegrityRisk.ContextDependent
                    ? OfficeContentSafetyRisk.ContextDependent
                    : OfficeContentSafetyRisk.Informational;
            string id = Hash(_format + "\n" + location + "\n" + OfficeContentConcealmentKind.NonPrintingUnicode + "\n" +
                item.Kind + "\n" + item.TextOffset.ToString(CultureInfo.InvariantCulture) + "\n" + item.CodePoint.ToString(CultureInfo.InvariantCulture) + "\n" + contentHash).Substring(0, 32);
            var contentFinding = new OfficeContentSafetyFinding(
                id,
                _format,
                OfficeContentConcealmentKind.NonPrintingUnicode,
                risk,
                location,
                "The native text contains " + item.Kind + " (" + item.UnicodeNotation + ") at UTF-16 offset " + item.TextOffset.ToString(CultureInfo.InvariantCulture) + ". This is text-integrity evidence, not proof of AI authorship.",
                "\\u" + item.CodePoint.ToString(item.CodePoint <= 0xFFFF ? "X4" : "X6", CultureInfo.InvariantCulture),
                item.TextLength,
                contentHash,
                false,
                Array.Empty<string>(),
                cleanupCapability,
                item.TextOffset,
                item.TextLength);
            _findings.Add(contentFinding);
            contentFindings.Add(contentFinding);
        }
        return contentFindings.AsReadOnly();
    }

    /// <summary>Adds one bounded adapter diagnostic.</summary>
    public void AddDiagnostic(string diagnostic) {
        if (string.IsNullOrWhiteSpace(diagnostic)) return;
        if (_diagnostics.Count >= 256) throw OfficeInspectionLimit.Exceeded("content-safety", "MaxDiagnostics", 256);
        _diagnostics.Add(Preview(diagnostic, 512));
    }

    /// <summary>Creates an immutable report in deterministic insertion order.</summary>
    public OfficeContentSafetyReport Build() => new OfficeContentSafetyReport(
        _format,
        _findings.AsReadOnly(),
        _textIntegrity.AsReadOnly(),
        _diagnostics.AsReadOnly());

    /// <summary>Verifies that every selected id exists, is unique, and has the required cleanup capability.</summary>
    public static IReadOnlyList<OfficeContentSafetyFinding> ResolveSelection(
        OfficeContentSafetyReport report,
        OfficeContentCleanupSelection selection) {
        ArgumentNullException.ThrowIfNull(report);
        ArgumentNullException.ThrowIfNull(selection);
        var byId = report.Findings.ToDictionary(item => item.Id, StringComparer.Ordinal);
        var resolved = new List<OfficeContentSafetyFinding>();
        foreach (string id in selection.FindingIds) {
            if (!byId.TryGetValue(id, out OfficeContentSafetyFinding? finding)) {
                throw new ArgumentException("A selected finding does not belong to the current inspection snapshot.", nameof(selection));
            }
            if (finding.CleanupCapability == OfficeContentCleanupCapability.ReportOnly) {
                throw new InvalidOperationException("The selected finding is report-only and cannot be safely removed by this adapter.");
            }
            resolved.Add(finding);
        }
        return resolved.AsReadOnly();
    }

    private static string ValidateFindingArguments(string location, string evidence, string? text) {
        ArgumentException.ThrowIfNullOrWhiteSpace(location);
        ArgumentException.ThrowIfNullOrWhiteSpace(evidence);
        return text ?? string.Empty;
    }

    private void EnsureCanCharge(int characters) {
        CancellationToken.ThrowIfCancellationRequested();
        if (characters < 0 || _characters > _options.MaxCharacters - characters) {
            throw OfficeInspectionLimit.Exceeded("content-safety", nameof(OfficeContentSafetyOptions.MaxCharacters), _options.MaxCharacters);
        }
    }

    private void Charge(int characters) {
        EnsureCanCharge(characters);
        _characters += characters;
    }

    private int RemainingFindingCapacity() => _options.MaxFindings - _findings.Count;

    private void EnsureFindingCapacity() {
        CancellationToken.ThrowIfCancellationRequested();
        if (RemainingFindingCapacity() <= 0) {
            throw OfficeInspectionLimit.Exceeded("content-safety", nameof(OfficeContentSafetyOptions.MaxFindings), _options.MaxFindings);
        }
    }

    private static string Hash(string value) {
        using SHA256 algorithm = SHA256.Create();
        byte[] hash = algorithm.ComputeHash(Encoding.UTF8.GetBytes(value));
        var builder = new StringBuilder(hash.Length * 2);
        foreach (byte item in hash) builder.Append(item.ToString("x2", CultureInfo.InvariantCulture));
        return builder.ToString();
    }

    private static string Preview(string value, int maximumCharacters) {
        var builder = new StringBuilder(Math.Min(value.Length, maximumCharacters));
        bool previousSpace = false;
        for (int index = 0; index < value.Length && builder.Length < maximumCharacters; index++) {
            char current = value[index];
            UnicodeCategory category = CharUnicodeInfo.GetUnicodeCategory(current);
            if (category == UnicodeCategory.Control || category == UnicodeCategory.Format || char.IsSurrogate(current)) {
                string notation = "\\u" + ((int)current).ToString("X4", CultureInfo.InvariantCulture);
                if (builder.Length + notation.Length > maximumCharacters) break;
                builder.Append(notation);
                previousSpace = false;
            } else if (char.IsWhiteSpace(current)) {
                if (!previousSpace) builder.Append(' ');
                previousSpace = true;
            } else {
                builder.Append(current);
                previousSpace = false;
            }
        }
        return builder.ToString().Trim();
    }
}
