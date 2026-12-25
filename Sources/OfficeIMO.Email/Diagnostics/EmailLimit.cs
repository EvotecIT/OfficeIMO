namespace OfficeIMO.Email;

/// <summary>Creates the failure of an email read or write that reaches one of its limits.</summary>
internal static class EmailLimit {
    internal static OfficeLimitExceededException Exceeded(string limitName, long? actual, long? limit) =>
        new(OfficeLimitOwners.Email, limitName, limit, actual, string.Concat(limitName, " exceeded: ", actual,
            " is greater than ", limit, "."));

    /// <summary>Reports a calendar or vCard part that is too large to be read as an Outlook item. The message is still usable.</summary>
    internal static EmailDiagnostic PartNotRead(string code, OfficeLimitExceededException exception, string part, string item, string location) =>
        new(code, "The " + part + " exceeds the limit " + exception.LimitName + " of " + exception.Limit?.ToString(CultureInfo.InvariantCulture) +
            ", so the message has no " + item + ". The part itself is still there.", OfficeDiagnosticSeverity.Warning, location, "semantic-projection",
            null, exception.LimitName, exception.Actual, exception.Limit, EmailDiagnosticDisposition.Observed, EmailDataLossRisk.Possible,
            "Read the part with VCardDocument.Load or IcsDocument.Load and a higher limit.", false, OfficeConversionLossKind.Omission);
}
