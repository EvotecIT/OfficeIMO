using OfficeIMO.Rtf;
using OfficeIMO.Rtf.Diagnostics;

namespace OfficeIMO.Email;

/// <summary>Projects Outlook HTML encapsulation through the owning OfficeIMO.Rtf engine.</summary>
internal static class MsgRtfBodyProjection {
    internal static string? TryGetEncapsulatedHtml(string? rtf, MsgParserState state, string location) {
        if (string.IsNullOrEmpty(rtf)) return null;

        try {
            RtfLoadOptions options = RtfLoadOptions.UntrustedDefaults;
            int maximum = checked((int)Math.Min(state.Options.MaxDecodedPropertyBytes, int.MaxValue));
            options.MaxInputBytes = maximum;
            options.Limits.MaxInputCharacters = maximum;
            options.Limits.MaxTextCharacters = maximum;
            RtfDocument result = RtfDocument.Parse(rtf!, options, state.CancellationToken);
            AddDiagnostics(result.Diagnostics, state.Diagnostics, location);
            string? html = result.HtmlEncapsulation?.Html;
            return string.IsNullOrWhiteSpace(html) ? null : html;
        } catch (OfficeLimitExceededException ex) when (ex.Owner == OfficeLimitOwners.RtfRead) {
            state.Diagnostics.Add(new EmailDiagnostic(
                "EMAIL_MSG_RTF_LIMIT_EXCEEDED",
                ex.Message,
                OfficeDiagnosticSeverity.Warning,
                location));
        } catch (Exception ex) when (ex is InvalidDataException || ex is FormatException || ex is ArgumentException) {
            state.Diagnostics.Add(new EmailDiagnostic(
                "EMAIL_MSG_RTF_PROJECTION_FAILED",
                ex.Message,
                OfficeDiagnosticSeverity.Warning,
                location));
        }
        return null;
    }

    private static void AddDiagnostics(
        IReadOnlyList<RtfDiagnostic> rtfDiagnostics,
        IList<EmailDiagnostic> emailDiagnostics,
        string location) {
        bool reportedTrailingContent = false;
        for (int index = 0; index < rtfDiagnostics.Count; index++) {
            RtfDiagnostic diagnostic = rtfDiagnostics[index];
            if (diagnostic.Severity == OfficeDiagnosticSeverity.Information) continue;
            // Outlook ends the body of contacts and tasks with CRLF and NUL, and can leave the end of an older, longer
            // body in place. RTF readers stop at the closing brace of the root group, and the RTF property keeps every byte.
            if (diagnostic.Code is "RTF010" or "RTF011") {
                if (!reportedTrailingContent) {
                    emailDiagnostics.Add(new EmailDiagnostic("EMAIL_MSG_RTF_TRAILING_CONTENT",
                        "The RTF body has content after its root group. It is kept in the RTF value and is not part of the body.",
                        OfficeDiagnosticSeverity.Information,
                        string.Concat(location, "@", diagnostic.Position.ToString(CultureInfo.InvariantCulture))));
                    reportedTrailingContent = true;
                }
                continue;
            }
            emailDiagnostics.Add(new EmailDiagnostic(
                string.Concat("EMAIL_MSG_RTF_", diagnostic.Code),
                diagnostic.Message,
                diagnostic.Severity == OfficeDiagnosticSeverity.Error
                    ? OfficeDiagnosticSeverity.Error
                    : OfficeDiagnosticSeverity.Warning,
                string.Concat(location, "@", diagnostic.Position.ToString(CultureInfo.InvariantCulture))));
        }
    }
}
