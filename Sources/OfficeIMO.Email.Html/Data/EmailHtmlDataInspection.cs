using OfficeIMO.ContentSafety;
using OfficeIMO.Email.Data;
using OfficeIMO.Html;

namespace OfficeIMO.Email;

/// <summary>Bounded metadata and HTML-policy evidence without body previews or attachment payloads.</summary>
public sealed class EmailHtmlDataInspectionReport {
    internal EmailHtmlDataInspectionReport(EmailDataInspectionReport metadata) { Metadata = metadata; }
    /// <summary>Snapshot from the canonical email-data owner.</summary>
    public EmailDataInspectionReport Metadata { get; }
    /// <summary>Completed, BodyLimitExceeded, InspectionUnavailable, NoHtmlBody or CatalogOnly. Only Completed qualifies the HTML sample.</summary>
    public string HtmlInspectionStatus { get; internal set; } = "CatalogOnly";
    /// <summary>Generic diagnostic code when the HTML engine cannot complete inspection; raw exception text is omitted.</summary>
    public string? HtmlDiagnosticCode { get; internal set; }
    /// <summary>Original HTML elements removed by the shared body projection's active-content policy.</summary>
    public int BlockedElementCount { get; internal set; }
    /// <summary>Original event-handler attributes removed by that policy.</summary>
    public int EventHandlerAttributeCount { get; internal set; }
    /// <summary>Bounded concealed-text findings without original text, content hashes or previews.</summary>
    public IReadOnlyList<EmailHtmlInspectionFinding> Findings { get; internal set; } = Array.Empty<EmailHtmlInspectionFinding>();
    /// <summary>Whether the finding sample reached its bound; additional findings may exist.</summary>
    public bool FindingLimitMayHaveBeenReached { get; internal set; }
    /// <summary>Advisory selected-body evidence, including plain text and bounded inline Base64. Null for catalog-only artifacts.</summary>
    public EmailBodyContentSafetyReport? BodyContentSafety { get; internal set; }
}

/// <summary>One concealed-text mechanism and risk classification, without the private text.</summary>
public sealed class EmailHtmlInspectionFinding {
    internal EmailHtmlInspectionFinding(string kind, string risk, bool instructionLike) { Kind = kind; Risk = risk; IsInstructionLike = instructionLike; }
    /// <summary>Shared HTML concealment mechanism.</summary>
    public string Kind { get; }
    /// <summary>Shared content-safety risk classification; this is not a malware verdict.</summary>
    public string Risk { get; }
    /// <summary>Whether bounded heuristics found instruction-like concealed text.</summary>
    public bool IsInstructionLike { get; }
}

/// <summary>HTML inspection of an opened email-data artifact.</summary>
public static class EmailDataArtifactHtmlExtensions {
    /// <summary>
    /// Returns the metadata of <see cref="EmailDataArtifact.Inspect"/> together with the active content and concealed text of the
    /// HTML body. The body and attachment streams stay as they are, and nothing is loaded from the network.
    /// </summary>
    /// <param name="artifact">Opened artifact.</param>
    /// <param name="options">Sample sizes, or null for the defaults.</param>
    /// <param name="maxHtmlCharacters">Longest HTML body to inspect.</param>
    /// <param name="cancellationToken">Cancels the inspection.</param>
    public static EmailHtmlDataInspectionReport InspectHtml(this EmailDataArtifact artifact, EmailDataInspectionOptions? options = null,
        int maxHtmlCharacters = 1000000, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(artifact);
        ValidateLimit(maxHtmlCharacters);
        var policy = options ?? new EmailDataInspectionOptions();
        var report = new EmailHtmlDataInspectionReport(artifact.Inspect(policy, cancellationToken));
        if (artifact.Email == null) return report;
        cancellationToken.ThrowIfCancellationRequested();
        string selected = !string.IsNullOrWhiteSpace(artifact.Email.Body.Html) ? artifact.Email.Body.Html! :
            !string.IsNullOrWhiteSpace(artifact.Email.Body.Rtf) ? artifact.Email.Body.Rtf! : artifact.Email.Body.Text ?? string.Empty;
        if (selected.Length > Math.Min(maxHtmlCharacters, 1000000)) {
            report.BodyContentSafety = new EmailBodyContentSafetyReport { InspectionStatus = "BodyLimitExceeded" };
        } else {
            try {
                report.BodyContentSafety = EmailBodyProjection.Create(artifact.Email, new EmailBodyProjectionOptions {
                    IncludeResources = false, IncludeResourceReferences = false, InspectContentSafety = true
                }).ContentSafety;
            } catch (Exception exception) when (exception is InvalidDataException || exception is OfficeLimitExceededException || exception is NotSupportedException) {
                report.BodyContentSafety = new EmailBodyContentSafetyReport {
                    InspectionStatus = "Unavailable",
                    FindingLimitMayHaveBeenReached = exception is OfficeLimitExceededException limit
                        && limit.Owner == "content-safety" && limit.LimitName == nameof(OfficeContentSafetyOptions.MaxFindings)
                };
            }
        }
        cancellationToken.ThrowIfCancellationRequested();
        string? html = artifact.Email.Body.Html;
        if (html == null) { report.HtmlInspectionStatus = "NoHtmlBody"; return report; }
        if (html.Length > maxHtmlCharacters) { report.HtmlInspectionStatus = "BodyLimitExceeded"; return report; }
        cancellationToken.ThrowIfCancellationRequested();
        try {
            OfficeContentSafetyReport safety = HtmlContentSafety.Inspect(html, new OfficeContentSafetyOptions {
                MaxInputBytes = checked((long)maxHtmlCharacters * 4), MaxCharacters = maxHtmlCharacters,
                MaxFindings = policy.MaxSamples, MaxPreviewCharacters = 1
            });
            cancellationToken.ThrowIfCancellationRequested();
            var native = HtmlConversionDocument.Parse(html).CreateSourceDocumentForConversion();
            var activity = EmailHtmlActiveContent.Inspect(native);
            cancellationToken.ThrowIfCancellationRequested();
            report.BlockedElementCount = activity.Elements; report.EventHandlerAttributeCount = activity.Attributes;
            report.Findings = Array.AsReadOnly(safety.Findings.Select(finding => new EmailHtmlInspectionFinding(
                finding.Kind.ToString(), finding.Risk.ToString(), finding.IsInstructionLike)).ToArray());
            report.FindingLimitMayHaveBeenReached = safety.Findings.Count >= policy.MaxSamples;
            report.HtmlInspectionStatus = "Completed";
        } catch (Exception exception) when (exception is InvalidDataException || exception is OfficeLimitExceededException || exception is NotSupportedException) {
            cancellationToken.ThrowIfCancellationRequested();
            report.HtmlInspectionStatus = "InspectionUnavailable";
            report.HtmlDiagnosticCode = "EMAIL_HTML_INSPECTION_UNAVAILABLE";
            report.FindingLimitMayHaveBeenReached = exception is OfficeLimitExceededException limit
                && limit.Owner == "content-safety" && limit.LimitName == nameof(OfficeContentSafetyOptions.MaxFindings);
        }
        return report;
    }
    private static void ValidateLimit(int maxHtmlCharacters) {
        if (maxHtmlCharacters <= 0 || maxHtmlCharacters > 2000000) throw new ArgumentOutOfRangeException(nameof(maxHtmlCharacters));
    }
}
