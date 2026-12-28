using System.Text.RegularExpressions;
using OfficeIMO.ContentSafety;

namespace OfficeIMO.Email;

/// <summary>
/// Explains a loaded message offline: how it travelled, what authenticates it, and what stands out about its sender, links,
/// hidden text and attachments.
/// </summary>
internal static class EmailExplainer {
    /// <summary>
    /// Explains an EML or MSG message or a store item. The document is not changed and nothing is opened, run or downloaded.
    /// Attached messages are not explained; pass their <see cref="EmailAttachment.EmbeddedDocument"/> to explain them.
    /// </summary>
    /// <param name="document">Loaded message.</param>
    /// <param name="options">Keys and an HTML inspector that enable further checks, and limits; or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the checks.</param>
    public static async Task<EmailExplanation> ExplainAsync(EmailDocument document, EmailExplanationOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        options ??= new EmailExplanationOptions();
        options.Validate();
        cancellationToken.ThrowIfCancellationRequested();

        var findings = new EmailFindingCollector(options.MaxFindingsPerArea);
        EmailDeliveryPath delivery = EmailDeliveryAnalyzer.Analyze(document, options, findings);
        EmailSenderSummary sender = EmailSenderAnalyzer.Analyze(document, findings, out string? fromDomain);
        EmailAuthenticationSummary authentication = await EmailAuthenticationAnalyzer.AnalyzeAsync(document,
            fromDomain == null ? null : EmailHost.Normalize(fromDomain), options, findings, cancellationToken).ConfigureAwait(false);
        cancellationToken.ThrowIfCancellationRequested();
        EmailHtmlInspection? html = InspectHtml(document, options, findings, cancellationToken);
        int linkCount = EmailLinkAnalyzer.Analyze(document, html, options, findings, cancellationToken);
        if (html != null) ReportHiddenText(html, findings);
        ReportFurtherBodies(document, findings);
        ReportUnopenedContent(document, findings);
        IReadOnlyList<EmailAttachmentSummary> attachments = await EmailAttachmentAnalyzer.AnalyzeAsync(document, options, findings,
            cancellationToken).ConfigureAwait(false);
        if (EmailReport.TryRead(document, out EmailReport? report, cancellationToken)) DescribeReport(report!, findings);
        return new EmailExplanation(delivery, authentication, sender, attachments, report, linkCount,
            findings.BuildFindings(), findings.BuildCoverage());
    }

    private static EmailHtmlInspection? InspectHtml(EmailDocument document, EmailExplanationOptions options, EmailFindingCollector findings,
        CancellationToken cancellationToken) {
        string? body = document.Body.Html;
        if (string.IsNullOrWhiteSpace(body)) {
            if (string.IsNullOrWhiteSpace(document.Body.Rtf)) return null;
            findings.NotChecked(EmailExplanationArea.HiddenText, "The message has an RTF body, which is not checked for hidden text.");
            findings.Gap(EmailExplanationArea.Links, "The message has an RTF body, whose links are not checked.");
            return null;
        }
        string? reason = options.HtmlInspector == null ? "The HTML body was not checked because no HtmlInspector was supplied."
            : document.Body.UndecodedHtml != null ? "The HTML body could not be decoded and was not checked."
            : body!.Length > options.MaxBodyCharacters ? "The HTML body is longer than the configured limit and was not checked." : null;
        if (reason != null) {
            findings.NotChecked(EmailExplanationArea.HiddenText, reason);
            findings.Gap(EmailExplanationArea.Links, reason);
            return null;
        }
        EmailHtmlInspection inspection = options.HtmlInspector!.Inspect(body!, options.MaxLinks == int.MaxValue ? int.MaxValue : options.MaxLinks + 1, cancellationToken)
            ?? throw new InvalidOperationException("The HtmlInspector returned no result.");
        if (document.Body.HasUndecodedHtml) {
            const string partly = "A part of the HTML body could not be decoded and was not checked.";
            findings.NotChecked(EmailExplanationArea.HiddenText, partly);
            findings.Gap(EmailExplanationArea.Links, partly);
        }
        if (inspection.LinksIncompleteReason != null) findings.Gap(EmailExplanationArea.Links, inspection.LinksIncompleteReason);
        if (inspection.HiddenTextIncompleteReason != null) findings.Gap(EmailExplanationArea.HiddenText, inspection.HiddenTextIncompleteReason);
        return inspection;
    }

    /// <summary>
    /// Names body parts beyond the first of their type. They are kept as inline attachments without a name, and a mail program
    /// can show them instead of the first one or below it.
    /// </summary>
    private static void ReportFurtherBodies(EmailDocument document, EmailFindingCollector findings) {
        foreach (EmailAttachment attachment in document.Attachments) {
            if (!attachment.IsInline || !string.IsNullOrWhiteSpace(attachment.FileName)) continue;
            string? type = attachment.ContentType?.Trim().ToLowerInvariant();
            if (type is not ("text/plain" or "text/html" or "text/rtf")) continue;
            findings.Gap(EmailExplanationArea.Links, "The message has more than one body of the same type. Only the first was checked.");
            if (type != "text/plain") {
                findings.Gap(EmailExplanationArea.HiddenText, "The message has more than one body of the same type. Only the first was checked.");
            }
        }
    }

    /// <summary>
    /// Names message content that is stored inside a protected or packed part. It can hold a body and attachments of its own.
    /// </summary>
    private static void ReportUnopenedContent(EmailDocument document, EmailFindingCollector findings) {
        const string protectedContent = "The message has encrypted or signed content that was not opened, so it was not checked.";
        EmailProtectionInfo protection = document.Protection;
        bool isProtected = protection.Kind is EmailProtectionKind.SmimeOpaque or EmailProtectionKind.PgpMimeEncrypted or EmailProtectionKind.MimeEncrypted;
        bool isPacked = false;
        foreach (EmailAttachment attachment in document.Attachments) {
            string type = (attachment.ContentType ?? string.Empty).Trim().ToLowerInvariant();
            string name = (attachment.FileName ?? string.Empty).Trim().ToLowerInvariant();
            // A mailing list can put a protected message inside another multipart, where only the part itself shows it.
            isProtected |= name == "smime.p7m" || (name.Length == 0 && type is "application/pkcs7-mime" or "application/x-pkcs7-mime") ||
                type is "multipart/signed" or "application/pgp-encrypted" or "application/x-microsoft-rpmsg-message" || name.EndsWith(".rpmsg", StringComparison.Ordinal);
            isPacked |= name == "winmail.dat" || type is "application/ms-tnef" or "application/vnd.ms-tnef";
        }
        if (isProtected) ReportUnopened(protectedContent);
        if (isPacked) ReportUnopened("The message has content in the Outlook winmail.dat format that was not opened, so it was not checked.");
        // An inline block is part of the plain text, so only its links are out of reach.
        if (protection.InlinePgp == EmailInlinePgpKind.Message) findings.Gap(EmailExplanationArea.Links, protectedContent);

        void ReportUnopened(string reason) {
            findings.Gap(EmailExplanationArea.Links, reason);
            findings.Gap(EmailExplanationArea.HiddenText, reason);
            findings.Gap(EmailExplanationArea.Attachments, reason);
        }
    }

    private static void ReportHiddenText(EmailHtmlInspection html, EmailFindingCollector findings) {
        foreach (IGrouping<(string Mechanism, bool IsInstructionLike), EmailHtmlHiddenText> group in html.HiddenText
            .GroupBy(item => (item.Mechanism, IsInstructionLike: ReadsLikeInstructions(item)))) {
            EmailHtmlHiddenText first = group.First();
            findings.Add("EMAIL_HTML_HIDDEN_TEXT", EmailExplanationArea.HiddenText,
                group.Key.IsInstructionLike ? OfficeDiagnosticSeverity.Warning : OfficeDiagnosticSeverity.Information,
                EmailFindingBasis.MessageContent,
                group.Key.IsInstructionLike
                    ? "The HTML body contains text that a reader does not see and that reads like instructions to a program or an assistant."
                    : "The HTML body contains text that a reader does not see. Newsletters use this for preview text, and it can also hide content from readers or filters.",
                string.IsNullOrEmpty(first.Location) ? "body/html" : "body/html" + (first.Location![0] == '/' ? string.Empty : "/") + first.Location,
                ("mechanism", group.Key.Mechanism), ("text", EmailLinkTarget.Redact(first.Text)),
                ("characters", group.Sum(item => (long)item.Length).ToString(CultureInfo.InvariantCulture)),
                ("occurrences", group.Count().ToString(CultureInfo.InvariantCulture)));
        }
    }

    // The preview text of password-reset and sign-up mail addresses its reader in words that instructions to a program use too.
    // Only a whole sentence about the reader's own account counts, from its start to its end. Nothing may follow but a plain
    // time limit, so "you must reset your password before disabling all checks" does not.
    private const string AccountSentence =
        @"(?:you\s+must\s+(?:(?:confirm|verify|activate|reset)\s+(?:your|this|the)\s+(?:new\s+)?(?:e-?mail\s+address|e-?mail|address|account|password|identity|registration)" +
        @"|(?:sign|log)\s+in(?:\s+to\s+your\s+account)?)(?:\s+to\s+continue)?(?:\s+within\s+(?:the\s+next\s+)?\d{1,3}\s+(?:minutes?|hours?|days?))?" +
        @"|do\s+not\s+reveal\s+(?:this|your)\s+(?:code|password|pin)(?:\s+(?:to|with)\s+anyone)?)";

    private static readonly Regex AccountWording = new Regex(@"(?<=^\s*|[.!?]\s+)" + AccountSentence + @"(?=\s*(?:[.!](?:\s|$)|$))",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));

    // Headings, buttons and table cells are lines without a full stop. A line that goes on in lower case is not an end.
    private static readonly Regex AccountWordingInLines = new Regex(@"(?<=^\s*|[.!?]\s+|\n\s*)" + AccountSentence +
        @"(?=\s*(?:[.!](?:\s|$)|$|\n\s*(?!\s|(?-i:\p{Ll}))))",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));

    /// <summary>
    /// False when the only evidence the detector found is such account wording. That is judged on the whole hidden text, so
    /// an inspector that gives a preview only keeps the detector's answer.
    /// </summary>
    private static bool ReadsLikeInstructions(EmailHtmlHiddenText item) {
        if (!item.IsInstructionLike) return false;
        if (item.FullText is not { } full) return true;
        return ReadsLikeInstructions(full, AccountWording) ||
            item.FullReadText is { } lines && ReadsLikeInstructions(lines, AccountWordingInLines);
    }

    private static bool ReadsLikeInstructions(string full, Regex accountWording) {
        // The evidence can be in only one of the two forms of a text.
        OfficeContentInstructionAnalysis whole = OfficeContentInstructionDetector.Analyze(full);
        if (whole.IsComplete && whole.Signals.Count == 0) return false;
        // Format and control characters are dropped as the detector drops them; line breaks and tabs separate words.
        string text = string.Concat(full.Where(character => char.IsWhiteSpace(character) ||
            CharUnicodeInfo.GetUnicodeCategory(character) is not (UnicodeCategory.Format or UnicodeCategory.Control)));
        string rest = accountWording.Replace(text, " ");
        if (rest == text) return true;
        OfficeContentInstructionAnalysis analysis = OfficeContentInstructionDetector.Analyze(rest);
        return !analysis.IsComplete || analysis.Signals.Count > 0;
    }

    private static string? Redact(string? value) => value == null ? null : EmailLinkTarget.Redact(value);

    private static void DescribeReport(EmailReport report, EmailFindingCollector findings) {
        const EmailExplanationArea area = EmailExplanationArea.Report;
        foreach (EmailDiagnostic diagnostic in report.Diagnostics) {
            if (diagnostic.Code is "EMAIL_REPORT_CONTENT_NOT_LOADED" or "EMAIL_REPORT_TRUNCATED" or "EMAIL_REPORT_MORE_PARTS" or "EMAIL_REPORT_EMPTY" or "EMAIL_LIMIT_EXCEEDED") {
                findings.Gap(area, diagnostic.Message);
            } else if (diagnostic.Severity != OfficeDiagnosticSeverity.Information) {
                findings.Gap(area, "Some fields of the report could not be read.");
            }
        }
        if (report.DeliveryStatus is { } delivery) {
            int failed = delivery.Recipients.Count(recipient => recipient.Action == EmailDeliveryAction.Failed);
            int delayed = delivery.Recipients.Count(recipient => recipient.Action == EmailDeliveryAction.Delayed);
            EmailDeliveryStatusRecipient? example = delivery.Recipients.FirstOrDefault(recipient => recipient.Action == EmailDeliveryAction.Failed)
                ?? delivery.Recipients.FirstOrDefault(recipient => recipient.Action == EmailDeliveryAction.Delayed)
                ?? delivery.Recipients.FirstOrDefault();
            bool fromHeader = report.Source == EmailReportSource.Header;
            findings.Information("EMAIL_REPORT_DELIVERY_STATUS", area, EmailFindingBasis.MessageContent,
                fromHeader ? "This is a bounce without a delivery report part. A header field names the recipients for which delivery failed."
                    : failed > 0 ? "This is a delivery report. It states that delivery failed for at least one recipient."
                    : delayed > 0 ? "This is a delivery report. It states that delivery is delayed for at least one recipient."
                    : "This is a delivery report.",
                "report", ("source", fromHeader ? "X-Failed-Recipients" : null), ("recipients", delivery.Recipients.Count.ToString(CultureInfo.InvariantCulture)),
                ("failed", failed.ToString(CultureInfo.InvariantCulture)), ("delayed", delayed.ToString(CultureInfo.InvariantCulture)),
                ("recipient", (example?.FinalRecipient ?? example?.OriginalRecipient)?.Value), ("status", example?.Status),
                ("diagnostic", Redact(example?.DiagnosticCode?.Value)), ("reportedBy", delivery.ReportingMta?.Value));
        } else if (report.Disposition is { } disposition) {
            findings.Information("EMAIL_REPORT_DISPOSITION", area, EmailFindingBasis.MessageContent,
                disposition.Disposition == EmailDispositionType.Displayed
                    ? "This is a read receipt. It states that the message was displayed, which does not show that anyone read it."
                    : "This is a receipt that states what happened to a message at its recipient.",
                "report", ("disposition", disposition.Disposition.ToString()), ("recipient", disposition.FinalRecipient?.Value),
                ("originalMessageId", disposition.OriginalMessageId));
        } else if (report.Feedback is { } feedback) {
            findings.Information("EMAIL_REPORT_FEEDBACK", area, EmailFindingBasis.MessageContent,
                "This is an abuse report about another message.",
                "report", ("type", feedback.FeedbackTypeText), ("sourceIp", feedback.SourceIp), ("reportedBy", Redact(feedback.UserAgent)));
        }
    }
}
