namespace OfficeIMO.Email;

/// <summary>Overall relationship between legacy and definition-based Outlook time-zone values.</summary>
public enum OutlookTimeZoneConsistencyStatus {
    /// <summary>The effective conversion fields match.</summary>
    Consistent,
    /// <summary>One or both representations are absent.</summary>
    Incomplete,
    /// <summary>One or both retained representations could not be decoded.</summary>
    Undecodable,
    /// <summary>The effective conversion fields disagree.</summary>
    Inconsistent
}

/// <summary>Structured comparison of PidLidTimeZoneStruct and TZDEFINITION.</summary>
public sealed class OutlookTimeZoneConsistencyReport {
    internal OutlookTimeZoneConsistencyReport(OutlookTimeZoneConsistencyStatus status,
        IReadOnlyList<EmailDiagnostic> diagnostics) { Status = status; Diagnostics = diagnostics; }
    /// <summary>Overall comparison status.</summary>
    public OutlookTimeZoneConsistencyStatus Status { get; }
    /// <summary>Fields that differ, are absent or could not be decoded. <see cref="EmailDiagnostic.Location"/> names the field.</summary>
    public IReadOnlyList<EmailDiagnostic> Diagnostics { get; }
    /// <summary>Whether both representations decoded and agree.</summary>
    public bool IsConsistent => Status == OutlookTimeZoneConsistencyStatus.Consistent;
}

/// <summary>Consistency checks required by MS-OXOCAL precedence rules.</summary>
internal static class OutlookTimeZoneConsistency {
    /// <summary>Compares the legacy structure with the rule effective for <paramref name="localYear"/>.</summary>
    internal static OutlookTimeZoneConsistencyReport Compare(OutlookTimeZoneStructure? legacy,
        OutlookTimeZoneDefinition? definition, int localYear) {
        if (localYear < 1 || localYear > 9999) throw new ArgumentOutOfRangeException(nameof(localYear));
        var issues = new List<EmailDiagnostic>();
        if (legacy == null || definition == null) {
            if (legacy == null) issues.Add(Issue("OUTLOOK_TIMEZONE_ABSENT", "PidLidTimeZoneStruct", "The legacy time-zone structure is absent."));
            if (definition == null) issues.Add(Issue("OUTLOOK_TIMEZONE_ABSENT", "TZDEFINITION", "The definition-based time-zone property is absent."));
            return new OutlookTimeZoneConsistencyReport(OutlookTimeZoneConsistencyStatus.Incomplete, issues);
        }
        if (!legacy.StateDecoded || !definition.StateDecoded) {
            if (!legacy.StateDecoded) issues.Add(Issue("OUTLOOK_TIMEZONE_UNDECODABLE", "PidLidTimeZoneStruct", legacy.DecodeError ?? "The legacy time-zone structure did not decode."));
            if (!definition.StateDecoded) issues.Add(Issue("OUTLOOK_TIMEZONE_UNDECODABLE", "TZDEFINITION", definition.DecodeError ?? "The definition-based time-zone property did not decode."));
            return new OutlookTimeZoneConsistencyReport(OutlookTimeZoneConsistencyStatus.Undecodable, issues);
        }
        OutlookTimeZoneRule effective;
        try {
            effective = definition.GetRule(localYear);
        } catch (InvalidOperationException exception) {
            issues.Add(Issue("OUTLOOK_TIMEZONE_UNDECODABLE", "TZDEFINITION", exception.Message));
            return new OutlookTimeZoneConsistencyReport(OutlookTimeZoneConsistencyStatus.Undecodable, issues);
        }
        Compare(issues, "BiasMinutes", legacy.Rule.BiasMinutes, effective.BiasMinutes);
        Compare(issues, "StandardBiasMinutes", legacy.Rule.StandardBiasMinutes,
            effective.StandardBiasMinutes);
        Compare(issues, "DaylightBiasMinutes", legacy.Rule.DaylightBiasMinutes,
            effective.DaylightBiasMinutes);
        if (!legacy.Rule.StandardTransition.Equals(effective.StandardTransition))
            issues.Add(Issue("OUTLOOK_TIMEZONE_MISMATCH", "StandardTransition", "The legacy and definition-based standard transitions differ."));
        if (!legacy.Rule.DaylightTransition.Equals(effective.DaylightTransition))
            issues.Add(Issue("OUTLOOK_TIMEZONE_MISMATCH", "DaylightTransition", "The legacy and definition-based daylight transitions differ."));
        return new OutlookTimeZoneConsistencyReport(issues.Count == 0
            ? OutlookTimeZoneConsistencyStatus.Consistent
            : OutlookTimeZoneConsistencyStatus.Inconsistent, issues);
    }

    private static EmailDiagnostic Issue(string code, string field, string message) =>
        new EmailDiagnostic(code, message, OfficeDiagnosticSeverity.Warning, field);

    private static void Compare(ICollection<EmailDiagnostic> issues, string field,
        int legacy, int definition) {
        if (legacy == definition) return;
        issues.Add(Issue("OUTLOOK_TIMEZONE_MISMATCH", field, string.Concat("Legacy value ",
            legacy.ToString(CultureInfo.InvariantCulture), " differs from definition value ",
            definition.ToString(CultureInfo.InvariantCulture), ".")));
    }
}
