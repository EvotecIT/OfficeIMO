using System.Globalization;

namespace OfficeIMO.Email.Store;

/// <summary>Projects Store-specific diagnostics into the common fidelity contract.</summary>
internal static class EmailStoreFidelityProjection {
    /// <summary>Explains which loss stopped an operation whose policy is Fail, and how to accept it.</summary>
    internal static string BlockedMessage(string operation, IEnumerable<EmailDiagnostic> diagnostics) {
        return string.Concat(operation, " reported a loss and LossPolicy is Fail, so nothing was written.", FirstLoss(diagnostics),
            " Set LossPolicy to Report to keep the result and its loss report.");
    }

    /// <summary>Explains why an export where every message failed wrote no mailbox.</summary>
    internal static string NothingWrittenMessage(IEnumerable<EmailDiagnostic> diagnostics) =>
        string.Concat("Every selected message failed, so nothing was written.", FirstLoss(diagnostics));

    /// <summary>Explains which loss a directory export met after writing the messages that kept their content.</summary>
    internal static string IncompleteMessage(long written, int attempted, IEnumerable<EmailDiagnostic> diagnostics) =>
        string.Concat("The export reported a loss and LossPolicy is Fail. It wrote ", written.ToString(CultureInfo.InvariantCulture), " of ",
            attempted.ToString(CultureInfo.InvariantCulture), " messages.", FirstLoss(diagnostics),
            " Set LossPolicy to Report to write every message and keep its loss in the report.");

    private static string FirstLoss(IEnumerable<EmailDiagnostic> diagnostics) {
        EmailDiagnostic[] all = diagnostics.ToArray();
        // A message that could not be read has an error without a loss.
        EmailDiagnostic? loss = all.FirstOrDefault(IsRefusedLoss) ?? all.FirstOrDefault(static diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Error);
        return loss == null ? string.Empty : string.Concat(" ", loss.Code, ": ", loss.Message);
    }

    internal static IReadOnlyList<OfficeDiagnostic> Project(
        IReadOnlyList<EmailDiagnostic> diagnostics) =>
        Project((IEnumerable<EmailDiagnostic>)diagnostics);

    internal static IReadOnlyList<OfficeDiagnostic> Project(
        IEnumerable<EmailDiagnostic> diagnostics) =>
        Array.AsReadOnly(diagnostics.Select(static diagnostic => new global::OfficeIMO.OfficeDiagnostic(
            diagnostic.Code,
            diagnostic.Severity,
            string.IsNullOrWhiteSpace(diagnostic.Message)
                ? diagnostic.Code + " was reported without a diagnostic message."
                : diagnostic.Message,
            diagnostic.Location,
            "OfficeIMO.Email.Store",
            diagnostic.LossKind)).ToArray());

    /// <summary>Creates the summary finding of a report, such as the number of items that were left out.</summary>
    internal static EmailDiagnostic Create(
        string code,
        string message,
        OfficeConversionLossKind lossKind,
        string? location = null) =>
        EmailDiagnostic.ForStore(code, message, lossKind == OfficeConversionLossKind.None
            ? OfficeDiagnosticSeverity.Information : OfficeDiagnosticSeverity.Warning, location, lossKind);

    internal static IReadOnlyList<EmailDiagnostic> Append(
        IReadOnlyList<EmailDiagnostic> diagnostics,
        params EmailDiagnostic[] additional) =>
        additional.Length == 0
            ? diagnostics
            : Array.AsReadOnly(diagnostics.Concat(additional).ToArray());

    internal static IReadOnlyList<EmailDiagnostic> AppendMissing(
        IReadOnlyList<EmailDiagnostic> diagnostics,
        IEnumerable<EmailDiagnostic> supplemental) {
        var aggregate = new List<EmailDiagnostic>(diagnostics);
        foreach (EmailDiagnostic candidate in supplemental) {
            if (aggregate.Any(existing => SameDiagnostic(existing, candidate))) continue;
            aggregate.Add(candidate);
        }
        return aggregate.Count == diagnostics.Count
            ? diagnostics
            : Array.AsReadOnly(aggregate.ToArray());
    }

    internal static IReadOnlyList<EmailDiagnostic> CollectWrite(
        IReadOnlyList<EmailDiagnostic> diagnostics,
        bool diagnosticsTruncated,
        string destinationPath) =>
        diagnosticsTruncated
            ? Append(diagnostics, Create(
                "EMAIL_STORE_PST_WRITE_DIAGNOSTICS_TRUNCATED",
                "Additional PST writer diagnostics exceeded the configured retention bound, so preservation cannot be proven.",
                OfficeConversionLossKind.Failure,
                destinationPath))
            : diagnostics;

    internal static IReadOnlyList<EmailDiagnostic> CollectExport(
        IEnumerable<EmailDiagnostic> reportDiagnostics,
        IEnumerable<IEnumerable<EmailDiagnostic>> entryDiagnostics,
        bool wasTruncated,
        string truncationCode,
        string truncationMessage,
        int omittedItems,
        string omissionCode,
        string omissionMessage,
        string? location) {
        var all = new List<EmailDiagnostic>(reportDiagnostics.Concat(entryDiagnostics.SelectMany(static item => item)));
        if (wasTruncated) {
            all.Add(Create(truncationCode, truncationMessage,
                OfficeConversionLossKind.Omission, location));
        }
        if (omittedItems > 0) {
            all.Add(Create(omissionCode, omissionMessage,
                OfficeConversionLossKind.Omission, location));
        }
        return all.AsReadOnly();
    }

    internal static bool HasLoss(EmailDiagnostic diagnostic) => diagnostic.LossKind != OfficeConversionLossKind.None;

    /// <summary>Whether <see cref="OfficeLossPolicy.Fail"/> refuses the loss. A signature policy that the caller chose can let a transport signature go.</summary>
    internal static bool IsRefusedLoss(EmailDiagnostic diagnostic) => HasLoss(diagnostic) && !EmailTransportIntegrity.IsAcceptedLoss(diagnostic);

    private static bool SameDiagnostic(
        EmailDiagnostic left,
        EmailDiagnostic right) =>
        left.LossKind == right.LossKind
        && string.Equals(left.Code, right.Code, StringComparison.Ordinal)
        && string.Equals(left.Message, right.Message, StringComparison.Ordinal)
        && string.Equals(left.Location, right.Location, StringComparison.Ordinal);
}
