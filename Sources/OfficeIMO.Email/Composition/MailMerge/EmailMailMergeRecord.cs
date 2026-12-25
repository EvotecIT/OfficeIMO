namespace OfficeIMO.Email;

/// <summary>
/// The values and attachments for one merged message. Names are matched ignoring case. A value can be text, a number, a
/// date, a Boolean, <see cref="EmailMailMergeHtml"/>, a nested dictionary, or a list of dictionaries for a repeated section.
/// </summary>
public sealed class EmailMailMergeRecord {
    private readonly Dictionary<string, object?> _values = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);
    private readonly List<Func<EmailAttachment>> _attachments = new List<Func<EmailAttachment>>();

    /// <summary>Creates a record from named values.</summary>
    /// <param name="values">Values keyed by field name. Names must be unique ignoring case.</param>
    public EmailMailMergeRecord(IEnumerable<KeyValuePair<string, object?>> values) {
        ArgumentNullException.ThrowIfNull(values);
        foreach (KeyValuePair<string, object?> pair in values) Add(pair.Key, pair.Value);
    }

    /// <summary>Creates a record from named text values, such as one row of a CSV file.</summary>
    /// <param name="values">Values keyed by field name. Names must be unique ignoring case.</param>
    public EmailMailMergeRecord(IEnumerable<KeyValuePair<string, string?>> values) {
        ArgumentNullException.ThrowIfNull(values);
        foreach (KeyValuePair<string, string?> pair in values) Add(pair.Key, pair.Value);
    }

    /// <summary>Gets the values supplied for this record.</summary>
    public IReadOnlyDictionary<string, object?> Values => _values;

    /// <summary>Gets the number of attachments added to this record.</summary>
    public int AttachmentCount => _attachments.Count;

    /// <summary>Adds an attachment to this record's message, after the attachments of the template.</summary>
    /// <param name="attachment">Attachment to add. Its content is shared with the merged message.</param>
    public EmailMailMergeRecord AddAttachment(EmailAttachment attachment) {
        ArgumentNullException.ThrowIfNull(attachment);
        _attachments.Add(attachment.CreateCopy);
        return this;
    }

    /// <summary>
    /// Adds a file to this record's message. The file is read when the record is merged, so a missing file fails only this
    /// record.
    /// </summary>
    /// <param name="path">File to attach.</param>
    /// <param name="options">Content type, inline placement and Content-ID, or null to attach a regular file.</param>
    public EmailMailMergeRecord AddAttachment(string path, EmailAttachmentOptions? options = null) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        _attachments.Add(() => new EmailDocument().AddAttachment(path, options));
        return this;
    }

    /// <summary>Adds content to this record's message under a file name.</summary>
    /// <param name="content">Attachment content.</param>
    /// <param name="fileName">Attachment file name.</param>
    /// <param name="options">Content type, inline placement and Content-ID, or null to attach a regular file.</param>
    public EmailMailMergeRecord AddAttachment(ReadOnlyMemory<byte> content, string fileName, EmailAttachmentOptions? options = null) {
        ArgumentException.ThrowIfNullOrWhiteSpace(fileName);
        _attachments.Add(() => new EmailDocument().AddAttachment(content, fileName, options));
        return this;
    }

    internal IEnumerable<EmailAttachment> CreateAttachments() => _attachments.Select(create => create());

    private void Add(string name, object? value) {
        if (string.IsNullOrWhiteSpace(name)) throw new ArgumentException("Record value names cannot be empty.", "values");
        if (_values.ContainsKey(name)) throw new ArgumentException("Record value names must be unique ignoring case: '" + name + "'.", "values");
        _values.Add(name, value);
    }
}

/// <summary>
/// HTML that the caller trusts. It is inserted into an HTML body as written, without encoding, so never build it from data
/// that other people supply.
/// </summary>
public sealed class EmailMailMergeHtml {
    /// <summary>Creates a trusted HTML value.</summary>
    /// <param name="html">HTML inserted into the HTML body unchanged.</param>
    /// <param name="text">Text used in the plain-text body, the subject and other places that cannot hold HTML.</param>
    public EmailMailMergeHtml(string html, string text) {
        Html = html ?? throw new ArgumentNullException(nameof(html));
        Text = text ?? throw new ArgumentNullException(nameof(text));
    }

    /// <summary>Gets the HTML inserted into the HTML body.</summary>
    public string Html { get; }
    /// <summary>Gets the text used where HTML cannot be shown.</summary>
    public string Text { get; }

    /// <inheritdoc />
    public override string ToString() => Text;
}
