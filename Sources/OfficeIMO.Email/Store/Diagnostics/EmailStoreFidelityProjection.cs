using System.Globalization;

namespace OfficeIMO.Email.Store;

/// <summary>Projects Store-specific diagnostics into the common fidelity contract.</summary>
internal static class EmailStoreFidelityProjection {
    /// <summary>Explains which loss stopped an operation whose policy is Fail, and how to accept it.</summary>
    internal static string BlockedMessage(string operation, IEnumerable<EmailStoreDiagnostic> diagnostics) {
        return string.Concat(operation, " reported a loss and LossPolicy is Fail, so nothing was written.", FirstLoss(diagnostics),
            " Set LossPolicy to Report to keep the result and its loss report.");
    }

    /// <summary>Explains why an export where every message failed wrote no mailbox.</summary>
    internal static string NothingWrittenMessage(IEnumerable<EmailStoreDiagnostic> diagnostics) =>
        string.Concat("Every selected message failed, so nothing was written.", FirstLoss(diagnostics));

    /// <summary>Explains which loss a directory export met after writing the messages that kept their content.</summary>
    internal static string IncompleteMessage(int written, int attempted, IEnumerable<EmailStoreDiagnostic> diagnostics) =>
        string.Concat("The export reported a loss and LossPolicy is Fail. It wrote ", written.ToString(CultureInfo.InvariantCulture), " of ",
            attempted.ToString(CultureInfo.InvariantCulture), " messages.", FirstLoss(diagnostics),
            " Set LossPolicy to Report to write every message and keep its loss in the report.");

    private static string FirstLoss(IEnumerable<EmailStoreDiagnostic> diagnostics) {
        EmailStoreDiagnostic? loss = diagnostics.FirstOrDefault(HasLoss);
        return loss == null ? string.Empty : string.Concat(" ", loss.Code, ": ", loss.Message);
    }

    internal static IReadOnlyList<OfficeDiagnostic> Project(
        IReadOnlyList<EmailStoreDiagnostic> diagnostics) =>
        Project((IEnumerable<EmailStoreDiagnostic>)diagnostics);

    internal static IReadOnlyList<OfficeDiagnostic> Project(
        IEnumerable<EmailStoreDiagnostic> diagnostics) =>
        Array.AsReadOnly(diagnostics.Select(static diagnostic => new global::OfficeIMO.OfficeDiagnostic(
            diagnostic.Code,
            global::OfficeIMO.OfficeDiagnosticSeverity.Warning,
            string.IsNullOrWhiteSpace(diagnostic.Message)
                ? diagnostic.Code + " was reported without a diagnostic message."
                : diagnostic.Message,
            diagnostic.Location,
            "OfficeIMO.Email.Store",
            ResolveLossKind(diagnostic))).ToArray());

    internal static OfficeDiagnostic Create(
        string code,
        string message,
        OfficeConversionLossKind lossKind,
        string? location = null) =>
        new global::OfficeIMO.OfficeDiagnostic(code, lossKind == global::OfficeIMO.OfficeConversionLossKind.None ? global::OfficeIMO.OfficeDiagnosticSeverity.Information : global::OfficeIMO.OfficeDiagnosticSeverity.Warning, message, location, "OfficeIMO.Email.Store", lossKind);

    internal static IReadOnlyList<OfficeDiagnostic> Append(
        IReadOnlyList<OfficeDiagnostic> diagnostics,
        params OfficeDiagnostic[] additional) =>
        additional.Length == 0
            ? diagnostics
            : Array.AsReadOnly(diagnostics.Concat(additional).ToArray());

    internal static IReadOnlyList<OfficeDiagnostic> AppendMissing(
        IReadOnlyList<OfficeDiagnostic> diagnostics,
        IEnumerable<OfficeDiagnostic> supplemental) {
        var aggregate = new List<OfficeDiagnostic>(diagnostics);
        foreach (OfficeDiagnostic candidate in supplemental) {
            if (aggregate.Any(existing => SameDiagnostic(existing, candidate))) continue;
            aggregate.Add(candidate);
        }
        return aggregate.Count == diagnostics.Count
            ? diagnostics
            : Array.AsReadOnly(aggregate.ToArray());
    }

    internal static IReadOnlyList<OfficeDiagnostic> ProjectWrite(
        IReadOnlyList<EmailStoreDiagnostic> diagnostics,
        bool diagnosticsTruncated,
        string destinationPath) {
        IReadOnlyList<OfficeDiagnostic> projected = Project(diagnostics);
        return diagnosticsTruncated
            ? Append(projected, Create(
                "EMAIL_STORE_PST_WRITE_DIAGNOSTICS_TRUNCATED",
                "Additional PST writer diagnostics exceeded the configured retention bound, so preservation cannot be proven.",
                OfficeConversionLossKind.Failure,
                destinationPath))
            : projected;
    }

    internal static IReadOnlyList<OfficeDiagnostic> ProjectExport(
        IEnumerable<EmailStoreDiagnostic> reportDiagnostics,
        IEnumerable<IEnumerable<EmailStoreDiagnostic>> entryDiagnostics,
        bool wasTruncated,
        string truncationCode,
        string truncationMessage,
        int omittedItems,
        string omissionCode,
        string omissionMessage,
        string? location) {
        IReadOnlyList<OfficeDiagnostic> projected =
            Project(reportDiagnostics.Concat(entryDiagnostics.SelectMany(static item => item)));
        var aggregate = new List<OfficeDiagnostic>(2);
        if (wasTruncated) {
            aggregate.Add(Create(truncationCode, truncationMessage,
                OfficeConversionLossKind.Omission, location));
        }
        if (omittedItems > 0) {
            aggregate.Add(Create(omissionCode, omissionMessage,
                OfficeConversionLossKind.Omission, location));
        }
        return Append(projected, aggregate.ToArray());
    }


    internal static bool HasLoss(EmailStoreDiagnostic diagnostic) =>
        ResolveLossKind(diagnostic) != OfficeConversionLossKind.None;

    private static OfficeConversionLossKind ResolveLossKind(EmailStoreDiagnostic diagnostic) {
        if (diagnostic.Disposition == EmailDiagnosticDisposition.Stopped) {
            return OfficeConversionLossKind.Failure;
        }
        if (diagnostic.Disposition == EmailDiagnosticDisposition.Skipped ||
            diagnostic.DataLossRisk == EmailDataLossRisk.Confirmed) {
            return OfficeConversionLossKind.Omission;
        }
        if (diagnostic.Severity == OfficeDiagnosticSeverity.Error) {
            return OfficeConversionLossKind.Failure;
        }
        if (diagnostic.Severity == OfficeDiagnosticSeverity.Warning ||
            diagnostic.Disposition == EmailDiagnosticDisposition.Recovered ||
            diagnostic.DataLossRisk == EmailDataLossRisk.Possible ||
            diagnostic.DataLossRisk == EmailDataLossRisk.Unknown) {
            return OfficeConversionLossKind.Approximation;
        }
        return OfficeConversionLossKind.None;
    }

    private static bool SameDiagnostic(
        OfficeDiagnostic left,
        OfficeDiagnostic right) =>
        left.LossKind == right.LossKind
        && string.Equals(left.Code, right.Code, StringComparison.Ordinal)
        && string.Equals(left.Message, right.Message, StringComparison.Ordinal)
        && string.Equals(left.Format, right.Format, StringComparison.Ordinal)
        && string.Equals(left.Location, right.Location, StringComparison.Ordinal);
}
