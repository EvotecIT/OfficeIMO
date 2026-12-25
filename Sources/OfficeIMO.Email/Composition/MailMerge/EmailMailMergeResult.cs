namespace OfficeIMO.Email;

/// <summary>Outcome for one field, or one section condition, processed by an email mail merge.</summary>
public enum EmailMailMergeFieldStatus {
    /// <summary>The supplied value was formatted and written.</summary>
    Merged,
    /// <summary>The value was missing or empty, so the fallback in the template was written.</summary>
    Fallback,
    /// <summary>No supplied value matched the name.</summary>
    MissingValue,
    /// <summary>The value could not be formatted as the template asks.</summary>
    UnsupportedFormatting,
    /// <summary>The template contains braces that could not be read as a field, so they were left as they are.</summary>
    MalformedField
}

/// <summary>The part of a message a template field belongs to.</summary>
public enum EmailMailMergePart {
    /// <summary>The subject.</summary>
    Subject,
    /// <summary>The plain-text body.</summary>
    TextBody,
    /// <summary>The HTML body.</summary>
    HtmlBody,
    /// <summary>A sender or recipient address or display name.</summary>
    Address,
    /// <summary>The name of an attachment.</summary>
    AttachmentName,
    /// <summary>Another header, such as List-Unsubscribe.</summary>
    Header
}

/// <summary>Result for one field in one merged message. A field inside a repeated section has one result per row.</summary>
public sealed class EmailMailMergeFieldResult {
    internal EmailMailMergeFieldResult(string name, EmailMailMergePart part, EmailMailMergeFieldStatus status, string? value, string message) {
        Name = name;
        Part = part;
        Status = status;
        Value = value;
        Message = message;
    }

    /// <summary>Gets the field or section name, or the text between the braces when it is malformed.</summary>
    public string Name { get; }
    /// <summary>Gets the part of the message that holds the field.</summary>
    public EmailMailMergePart Part { get; }
    /// <summary>Gets the merge outcome.</summary>
    public EmailMailMergeFieldStatus Status { get; }
    /// <summary>Gets the formatted value before it was encoded for its part, or null when none was written.</summary>
    public string? Value { get; }
    /// <summary>Gets a human-readable diagnostic.</summary>
    public string Message { get; }
}

/// <summary>The message merged from one record, with what the merge found on the way.</summary>
public sealed class EmailMailMergeResult {
    internal EmailMailMergeResult(int recordIndex, EmailMailMergeRecord? record, EmailDocument? document,
        IReadOnlyList<EmailMailMergeFieldResult> fields, IReadOnlyList<string> unusedValueNames,
        IReadOnlyList<EmailDiagnostic> diagnostics, Exception? error) {
        RecordIndex = recordIndex;
        Record = record;
        Document = document;
        Fields = fields;
        UnusedValueNames = unusedValueNames;
        Diagnostics = diagnostics;
        Error = error;
    }

    /// <summary>Gets the zero-based index of the record in the source sequence.</summary>
    public int RecordIndex { get; }
    /// <summary>Gets the record that was merged, or null when the source sequence held null at this index.</summary>
    public EmailMailMergeRecord? Record { get; }
    /// <summary>Gets the merged message, or null when the record could not be merged.</summary>
    public EmailDocument? Document { get; }
    /// <summary>Gets why the record could not be merged, or null when a message was created.</summary>
    public Exception? Error { get; }
    /// <summary>Gets the result of every field that was reached.</summary>
    public IReadOnlyList<EmailMailMergeFieldResult> Fields { get; }
    /// <summary>Gets the record's own value names that the template never mentions, in name order.</summary>
    public IReadOnlyList<string> UnusedValueNames { get; }
    /// <summary>Gets notes about values that were changed to fit their place, such as removed line breaks.</summary>
    public IReadOnlyList<EmailDiagnostic> Diagnostics { get; }

    /// <summary>Gets whether a message was created.</summary>
    public bool Succeeded => Document != null;
    /// <summary>Gets the number of fields written from a supplied value or a fallback.</summary>
    public int MergedCount => Fields.Count(IsWritten);
    /// <summary>Gets unique missing value names, in name order.</summary>
    public IReadOnlyList<string> MissingValueNames => Fields
        .Where(result => result.Status == EmailMailMergeFieldStatus.MissingValue)
        .Select(result => result.Name)
        .Distinct(StringComparer.OrdinalIgnoreCase)
        .OrderBy(name => name, StringComparer.OrdinalIgnoreCase)
        .ToArray();
    /// <summary>Gets whether a message was created and every field in it was written.</summary>
    public bool IsComplete => Succeeded && Fields.All(IsWritten);

    /// <summary>Throws when the record failed or left fields unwritten; otherwise returns this result.</summary>
    public EmailMailMergeResult EnsureComplete() {
        string prefix = "Record " + RecordIndex.ToString(CultureInfo.InvariantCulture) + ": ";
        if (Error != null) throw new InvalidOperationException(prefix + Error.Message, Error);
        if (!IsComplete) {
            throw new InvalidOperationException(prefix + string.Join(Environment.NewLine,
                Fields.Where(field => !IsWritten(field)).Select(field => field.Message).Distinct()));
        }
        return this;
    }

    private static bool IsWritten(EmailMailMergeFieldResult field) =>
        field.Status is EmailMailMergeFieldStatus.Merged or EmailMailMergeFieldStatus.Fallback;
}
