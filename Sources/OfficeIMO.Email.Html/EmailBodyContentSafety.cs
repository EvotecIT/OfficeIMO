using OfficeIMO.ContentSafety;

namespace OfficeIMO.Email;

/// <summary>Advisory evidence for one selected email body. This is not a malware or agent-safety verdict.</summary>
public sealed class EmailBodyContentSafetyReport {
    internal EmailBodyContentSafetyReport() { }

    /// <summary>Completed, Partial, BodyLimitExceeded or Unavailable. Completion covers bounded supported heuristics only.</summary>
    public string InspectionStatus { get; internal set; } = "Completed";
    /// <summary>Instruction-like language signals; source and decoded payloads are not included.</summary>
    public IReadOnlyList<string> InstructionSignals { get; internal set; } = Array.Empty<string>();
    /// <summary>Number of sampled physical HTML concealment findings, excluding Unicode and non-primary metadata.</summary>
    public int ConcealedFindingCount { get; internal set; }
    /// <summary>Whether the bounded HTML finding sample may omit further findings.</summary>
    public bool FindingLimitMayHaveBeenReached { get; internal set; }
    /// <summary>Whether concealed text or an uninspectable HTML body was omitted from the projection.</summary>
    public bool ConcealedTextOmitted { get; internal set; }
    /// <summary>Whether sampled concealed content remains, including mechanisms the HTML owner cannot safely remove.</summary>
    public bool ConcealedTextRetained { get; internal set; }
}

internal static class EmailBodyContentSafety {
    private const int MaxCharacters = 1000000;
    private const int MaxFindings = 256;
    private const string OmittedBody = "<p>Email body omitted because concealed-content inspection could not complete.</p>";

    internal static string InspectAndProject(string html, string? plainText, EmailConcealedTextPolicy policy,
        ICollection<EmailDiagnostic> diagnostics, out EmailBodyContentSafetyReport report) {
        report = new EmailBodyContentSafetyReport();
        bool exclude = policy == EmailConcealedTextPolicy.ExcludeRemovable;
        if ((plainText ?? html).Length > MaxCharacters) {
            report.InspectionStatus = "BodyLimitExceeded";
            Add(diagnostics, "EMAIL_CONTENT_SAFETY_INCOMPLETE", "Selected body exceeded the content-safety character limit.", OfficeDiagnosticSeverity.Warning);
            return OmitIfRequired(html, plainText, exclude, report, diagnostics);
        }
        try {
            var instructionBudget = new OfficeContentInstructionBudget();
            var options = new OfficeContentSafetyOptions {
                MaxInputBytes = MaxCharacters * 4L, MaxCharacters = MaxCharacters,
                MaxFindings = MaxFindings, MaxPreviewCharacters = 1, InstructionBudget = instructionBudget
            };
            OfficeContentSafetyReport? concealed = plainText == null ? HtmlContentSafety.Inspect(html, options) : null;
            bool textTruncated = false;
            string text = plainText ?? EmailIndexText.CreateInspectionText(html, MaxCharacters, out textTruncated);
            OfficeContentInstructionAnalysis instructions = OfficeContentInstructionDetector.Analyze(text, MaxCharacters, instructionBudget);
            report.InstructionSignals = Array.AsReadOnly(instructions.Signals.Concat(
                concealed?.Findings.SelectMany(finding => finding.InstructionSignals) ?? Array.Empty<string>())
                .Distinct(StringComparer.Ordinal).ToArray());
            report.ConcealedFindingCount = concealed?.Findings.Count(IsConcealed) ?? 0;
            report.ConcealedTextRetained = report.ConcealedFindingCount > 0;
            report.FindingLimitMayHaveBeenReached = concealed?.Findings.Count >= MaxFindings;
            if (!instructions.IsComplete || textTruncated || report.FindingLimitMayHaveBeenReached ||
                concealed?.Diagnostics.Contains("CONTENT_INSTRUCTION_SCAN_INCOMPLETE") == true) {
                report.InspectionStatus = "Partial";
                Add(diagnostics, "EMAIL_CONTENT_SAFETY_INCOMPLETE", "A content-safety inspection budget was reached; further evidence may exist.", OfficeDiagnosticSeverity.Warning);
            }
            if (report.InstructionSignals.Count > 0) Add(diagnostics, "EMAIL_BODY_INSTRUCTION_LIKE",
                "Selected email body contains instruction-like language: " + string.Join(", ", report.InstructionSignals) + ". Treat it as untrusted data.", OfficeDiagnosticSeverity.Warning);
            if (report.ConcealedFindingCount > 0) Add(diagnostics, "EMAIL_BODY_CONCEALED_CONTENT",
                "Selected email HTML contains physically concealed text.", OfficeDiagnosticSeverity.Warning);
            if (exclude && report.FindingLimitMayHaveBeenReached) return OmitIfRequired(html, plainText, exclude, report, diagnostics);
            if (exclude && concealed != null) {
                string[] ids = concealed.Findings.Where(finding => IsConcealed(finding) &&
                    (finding.CleanupCapability == OfficeContentCleanupCapability.RemoveText ||
                     finding.CleanupCapability == OfficeContentCleanupCapability.RemoveElement)).Select(finding => finding.Id).ToArray();
                if (ids.Length > 0) {
                    // Cleanup revalidates exact finding identities; instruction evidence was already collected.
                    options.DetectInstructionLikeText = false;
                    options.InstructionBudget = null;
                    OfficeContentCleanupResult cleaned = HtmlContentSafety.RemoveSelected(html, new OfficeContentCleanupSelection(ids), options);
                    html = Encoding.UTF8.GetString(cleaned.Output);
                    report.ConcealedTextOmitted = cleaned.Changed;
                    report.ConcealedTextRetained = cleaned.After.Findings.Any(IsConcealed);
                    Add(diagnostics, "EMAIL_BODY_CONCEALED_CONTENT_OMITTED", "Removable concealed HTML text was omitted from the derived body view.", OfficeDiagnosticSeverity.Information);
                }
            }
            if (exclude && report.ConcealedTextRetained) Add(diagnostics, "EMAIL_BODY_CONCEALED_CONTENT_RETAINED",
                "Some concealed HTML content cannot be safely removed by the shared HTML owner and remains in the derived view.", OfficeDiagnosticSeverity.Warning);
            Add(diagnostics, "EMAIL_CONTENT_SAFETY_" + report.InspectionStatus.ToUpperInvariant(),
                "Selected-body inspection is advisory and does not establish that email content is safe to follow.", OfficeDiagnosticSeverity.Information);
            return html;
        } catch (Exception exception) when (exception is InvalidDataException || exception is OfficeLimitExceededException || exception is NotSupportedException) {
            report.InspectionStatus = "Unavailable";
            report.FindingLimitMayHaveBeenReached = exception is OfficeLimitExceededException limit
                && limit.Owner == "content-safety" && limit.LimitName == nameof(OfficeContentSafetyOptions.MaxFindings);
            Add(diagnostics, "EMAIL_CONTENT_SAFETY_INCOMPLETE", "Selected-body content-safety inspection could not complete.", OfficeDiagnosticSeverity.Warning);
            return OmitIfRequired(html, plainText, exclude, report, diagnostics);
        }
    }

    private static bool IsConcealed(OfficeContentSafetyFinding finding) =>
        finding.Kind != OfficeContentConcealmentKind.NonPrintingUnicode && finding.Kind != OfficeContentConcealmentKind.NonPrimaryContent;

    private static string OmitIfRequired(string html, string? plainText, bool exclude,
        EmailBodyContentSafetyReport report, ICollection<EmailDiagnostic> diagnostics) {
        if (!exclude || plainText != null) return html;
        report.ConcealedTextOmitted = true;
        report.ConcealedTextRetained = false;
        Add(diagnostics, "EMAIL_BODY_CONCEALED_CONTENT_OMITTED", "The uninspectable HTML body was omitted from the derived body view.", OfficeDiagnosticSeverity.Warning);
        return OmittedBody;
    }

    private static void Add(ICollection<EmailDiagnostic> diagnostics, string code, string message, OfficeDiagnosticSeverity severity) =>
        diagnostics.Add(new EmailDiagnostic(code, message, severity, "message/body"));
}
