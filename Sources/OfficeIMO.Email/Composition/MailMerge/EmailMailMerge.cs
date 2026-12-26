namespace OfficeIMO.Email;

/// <summary>Creates one message for each record from a message template with <c>{{Name}}</c> fields.</summary>
/// <remarks>
/// <para>Fields work in the subject, both bodies, sender and recipient addresses and names, attachment names, and other
/// headers. <c>{{Name:format|fallback}}</c> formats a value and says what to write when it is missing or empty.
/// <c>{{#Name}}...{{/Name}}</c> keeps its content when the value is true or not empty, <c>{{^Name}}...{{/Name}}</c> when it
/// is not, and <c>{{#each Name}}...{{/each Name}}</c> repeats it for every row of a list.</para>
/// <para>Values are encoded for the place they are written to. They cannot add markup, headers or recipients, and templates
/// cannot run code. No message is sent.</para>
/// </remarks>
public static class EmailMailMerge {
    /// <summary>Merges a template with records, one message at a time as the caller asks for the next result.</summary>
    /// <param name="template">Message to use as the template. It is read once and not changed. When its attachments are kept in
    /// temporary files, do not dispose it before the merged messages are saved.</param>
    /// <param name="records">Records to merge. They are requested one by one.</param>
    /// <param name="options">Formatting and error handling, or null for the defaults.</param>
    /// <param name="cancellationToken">Token that ends the merge, also while a record is being merged.</param>
    /// <returns>One result for each record, in order. A record that cannot be merged has an error instead of a message.</returns>
    /// <exception cref="InvalidOperationException">The template cannot be merged, for example because a section has no end.
    /// <see cref="InspectTemplate"/> lists every problem.</exception>
    public static IEnumerable<EmailMailMergeResult> Execute(EmailDocument template, IEnumerable<EmailMailMergeRecord> records,
        EmailMailMergeOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(template);
        ArgumentNullException.ThrowIfNull(records);
        MailMergeMessageTemplate prepared = MailMergeMessageTemplate.Create(template);
        string[] problems = prepared.Findings.Issues.Where(issue => issue.Severity == OfficeDiagnosticSeverity.Error).Select(issue => issue.Message).ToArray();
        if (problems.Length > 0) throw new InvalidOperationException(string.Join(Environment.NewLine, problems));
        return Merge(prepared, records, options?.Copy() ?? new EmailMailMergeOptions(), cancellationToken);
    }

    /// <summary>Lists the fields and sections of a template and the problems found in it.</summary>
    /// <param name="template">Message to inspect. It is not changed.</param>
    /// <param name="valueNames">Names that the records supply. When given, fields and sections without one are reported. Names
    /// inside repeated sections are not checked, because their rows can supply them.</param>
    public static EmailMailMergeTemplateInspection InspectTemplate(EmailDocument template, IEnumerable<string>? valueNames = null) {
        ArgumentNullException.ThrowIfNull(template);
        MailMergeTemplateFindings findings = MailMergeMessageTemplate.Create(template).Findings;
        if (valueNames != null) {
            var supplied = new HashSet<string>(valueNames, StringComparer.OrdinalIgnoreCase);
            foreach (KeyValuePair<string, EmailMailMergePart> name in findings.RecordNames.OrderBy(item => item.Key, StringComparer.OrdinalIgnoreCase)) {
                string own = MailMergeTemplateFindings.WithoutThis(name.Key);
                if (supplied.Contains(name.Key) || supplied.Contains(own) || supplied.Contains(own.Split('.')[0])) continue;
                findings.Add(EmailDiagnosticCodes.MergeMissingValue, name.Value, name.Key, "'" + name.Key + "' has no supplied value.", preventsMerge: false);
            }
        }
        return new EmailMailMergeTemplateInspection(findings.FieldNames, findings.SectionNames, findings.EachNames, findings.Issues);
    }

    private static IEnumerable<EmailMailMergeResult> Merge(MailMergeMessageTemplate template, IEnumerable<EmailMailMergeRecord> records,
        EmailMailMergeOptions options, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        using IEnumerator<EmailMailMergeRecord?> source = records.GetEnumerator();
        for (int index = 0; ; index++) {
            // A cancelled merge must not make the source produce another record.
            cancellationToken.ThrowIfCancellationRequested();
            if (!source.MoveNext()) yield break;
            cancellationToken.ThrowIfCancellationRequested();
            EmailMailMergeResult result = template.Merge(index, source.Current, options, cancellationToken);
            yield return result;
            if (!options.ContinueOnError && !result.Succeeded) yield break;
        }
    }
}
