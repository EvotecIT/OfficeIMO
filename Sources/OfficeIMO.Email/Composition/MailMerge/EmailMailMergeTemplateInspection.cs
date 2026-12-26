namespace OfficeIMO.Email;

/// <summary>Describes the fields and sections of a message template and the problems found in it.</summary>
public sealed class EmailMailMergeTemplateInspection {
    internal EmailMailMergeTemplateInspection(IEnumerable<string> fieldNames, IEnumerable<string> conditionalSectionNames,
        IEnumerable<string> repeatingSectionNames, IReadOnlyList<EmailDiagnostic> issues) {
        FieldNames = Sort(fieldNames);
        ConditionalSectionNames = Sort(conditionalSectionNames);
        RepeatingSectionNames = Sort(repeatingSectionNames);
        Issues = issues;
    }

    /// <summary>Gets unique field names, in name order.</summary>
    public IReadOnlyList<string> FieldNames { get; }
    /// <summary>Gets unique names used by conditional sections, in name order.</summary>
    public IReadOnlyList<string> ConditionalSectionNames { get; }
    /// <summary>Gets unique names used by repeated sections, in name order.</summary>
    public IReadOnlyList<string> RepeatingSectionNames { get; }
    /// <summary>Gets the problems found. A merge refuses the template when one is an error. <see cref="EmailDiagnostic.Location"/> names the message part and the field.</summary>
    public IReadOnlyList<EmailDiagnostic> Issues { get; }
    /// <summary>Gets whether no problems were found.</summary>
    public bool IsValid => Issues.Count == 0;

    /// <summary>Throws when problems were found; otherwise returns this inspection.</summary>
    public EmailMailMergeTemplateInspection EnsureValid() {
        if (!IsValid) throw new InvalidOperationException(string.Join(Environment.NewLine, Issues.Select(issue => issue.Message)));
        return this;
    }

    private static IReadOnlyList<string> Sort(IEnumerable<string> names) => names
        .Distinct(StringComparer.OrdinalIgnoreCase)
        .OrderBy(name => name, StringComparer.OrdinalIgnoreCase)
        .ToArray();
}
