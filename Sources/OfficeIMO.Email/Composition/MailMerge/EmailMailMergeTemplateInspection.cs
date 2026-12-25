namespace OfficeIMO.Email;

/// <summary>Kind of problem found in a message template.</summary>
public enum EmailMailMergeTemplateIssueKind {
    /// <summary>A field or section has no supplied value.</summary>
    MissingValue,
    /// <summary>Braces could not be read as a field. They stay in the merged messages.</summary>
    MalformedField,
    /// <summary>A section start has no matching end.</summary>
    UnmatchedSectionStart,
    /// <summary>A section end has no matching start.</summary>
    UnmatchedSectionEnd,
    /// <summary>A section end names a different section than the one that is open.</summary>
    MismatchedSectionEnd,
    /// <summary>A section starts and ends in different HTML elements that also hold other content.</summary>
    SectionCrossesElements,
    /// <summary>A field is in a place where a value could run code or change the markup, such as a script or an event attribute.</summary>
    UnsupportedLocation,
    /// <summary>The message has a rich-text body. It is left out when a text or HTML body is available, and cannot be merged otherwise.</summary>
    RichTextBody,
    /// <summary>The item is signed, encrypted, or not a message, so it cannot be used as a template.</summary>
    UnsupportedMessage
}

/// <summary>One problem found in a message template.</summary>
public sealed class EmailMailMergeTemplateIssue {
    internal EmailMailMergeTemplateIssue(EmailMailMergeTemplateIssueKind kind, EmailMailMergePart? part, string name, string message, bool preventsMerge) {
        Kind = kind;
        Part = part;
        Name = name;
        Message = message;
        PreventsMerge = preventsMerge;
    }

    /// <summary>Gets the kind of problem.</summary>
    public EmailMailMergeTemplateIssueKind Kind { get; }
    /// <summary>Gets the part of the message with the problem, or null when it concerns the whole message.</summary>
    public EmailMailMergePart? Part { get; }
    /// <summary>Gets the field or section name related to the problem, or an empty string.</summary>
    public string Name { get; }
    /// <summary>Gets a human-readable description.</summary>
    public string Message { get; }
    /// <summary>Gets whether a merge refuses the template because of this problem.</summary>
    public bool PreventsMerge { get; }
}

/// <summary>Describes the fields and sections of a message template and the problems found in it.</summary>
public sealed class EmailMailMergeTemplateInspection {
    internal EmailMailMergeTemplateInspection(IEnumerable<string> fieldNames, IEnumerable<string> conditionalSectionNames,
        IEnumerable<string> repeatingSectionNames, IReadOnlyList<EmailMailMergeTemplateIssue> issues) {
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
    /// <summary>Gets the problems found.</summary>
    public IReadOnlyList<EmailMailMergeTemplateIssue> Issues { get; }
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
