using OfficeIMO.Drawing;

namespace OfficeIMO.Email;

/// <summary>The lines above a quoted message that say whose it is. Everything the original supplies is kept apart from the wording.</summary>
internal sealed class EmailQuoteIntroduction {
    // A message can name thousands of recipients, and a name can have any length.
    private const int MaxRecipients = 50;
    private const int MaxValueCharacters = 500;
    private const char FirstStrongIsolate = '\u2068';
    private const char PopDirectionalIsolate = '\u2069';

    private readonly List<Part[]> _lines = new List<Part[]>();

    private readonly struct Part {
        internal Part(string text, bool isValue = false) {
            Text = text;
            IsValue = isValue;
        }

        internal string Text { get; }
        /// <summary>Whether the text comes from the original.</summary>
        internal bool IsValue { get; }
    }

    private EmailQuoteIntroduction() { }

    internal static EmailQuoteIntroduction Create(EmailDocument original, bool forward, EmailCompositionOptions options) {
        var result = new EmailQuoteIntroduction();
        EmailQuoteWording wording = options.Wording;
        EmailQuoteHeader header = options.QuoteHeader != EmailQuoteHeader.Automatic ? options.QuoteHeader : forward ? EmailQuoteHeader.Details : EmailQuoteHeader.Line;
        if (header == EmailQuoteHeader.None) return result;
        string? sender = Describe(original.From) ?? Describe(original.Sender);
        string? date = Format(original.Date, wording);
        if (header == EmailQuoteHeader.Line) {
            if (sender != null || date != null) result._lines.Add(Fill(date == null ? wording.LineWithoutDate : wording.Line, date, sender, wording.UnknownSender));
            return result;
        }
        if (forward && wording.ForwardedMessage.Length > 0) result._lines.Add(new[] { new Part(wording.ForwardedMessage) });
        Add(wording.From, sender);
        Add(wording.Sent, date);
        Add(wording.To, Describe(original.Recipients, EmailRecipientKind.To));
        Add(wording.Cc, Describe(original.Recipients, EmailRecipientKind.Cc));
        Add(wording.Subject, Clean(original.Subject));
        return result;

        void Add(string label, string? value) {
            if (value != null) result._lines.Add(new[] { new Part(label.Length == 0 ? label : label + " "), new Part(value, isValue: true) });
        }
    }

    internal bool IsEmpty => _lines.Count == 0;

    /// <summary>Gets the lines as text. A value in a right-to-left script is isolated, so it does not reorder the words around it.</summary>
    internal string ToText() => string.Join("\r\n", _lines.Select(line => string.Concat(line.Select(part =>
        part.IsValue && OfficeTextElements.ContainsRightToLeft(part.Text) ? FirstStrongIsolate + part.Text + PopDirectionalIsolate : part.Text))));

    /// <summary>Gets the lines as markup, or nothing when there are none. The caller has the encoder for its markup.</summary>
    internal string ToHtml(Func<string, string> encode) {
        if (IsEmpty) return string.Empty;
        bool isRightToLeft = _lines.Any(line => line.Any(part => !part.IsValue && OfficeTextElements.ContainsRightToLeft(part.Text)));
        return string.Concat(isRightToLeft ? "<div dir=\"rtl\">" : "<div>", string.Join("<br>", _lines.Select(line => string.Concat(line.Select(part =>
            part.IsValue ? "<bdi>" + encode(part.Text) + "</bdi>" : encode(part.Text))))), "</div>");
    }

    /// <summary>Fills in a line in one pass, so a name that looks like a placeholder stays a name.</summary>
    private static Part[] Fill(string line, string? date, string? sender, string unknownSender) {
        var parts = new List<Part>();
        int start = 0;
        while (start < line.Length) {
            int open = line.IndexOf('{', start);
            string? name = open < 0 ? null : new[] { "{date}", "{sender}" }.FirstOrDefault(value => string.CompareOrdinal(line, open, value, 0, value.Length) == 0);
            int end = open < 0 ? line.Length : name == null ? open + 1 : open;
            if (end > start) parts.Add(new Part(line.Substring(start, end - start)));
            if (name == "{date}" && date != null) parts.Add(new Part(date, isValue: true));
            else if (name == "{sender}") parts.Add(sender == null ? new Part(unknownSender) : new Part(sender, isValue: true));
            start = end + (name?.Length ?? 0);
        }
        return parts.ToArray();
    }

    private static string? Describe(IEnumerable<EmailRecipient> recipients, EmailRecipientKind kind) {
        string[] people = recipients.Where(recipient => recipient.Kind == kind).Select(recipient => Describe(recipient.Address)).Where(value => value != null).ToArray()!;
        if (people.Length == 0) return null;
        string list = string.Join("; ", people.Take(MaxRecipients));
        return people.Length <= MaxRecipients ? list : string.Concat(list, "; \u2026 (+", (people.Length - MaxRecipients).ToString(CultureInfo.InvariantCulture), ")");
    }

    private static string? Format(DateTimeOffset? date, EmailQuoteWording wording) {
        try {
            return date?.ToString(wording.DateFormat, wording.Culture);
        } catch (ArgumentOutOfRangeException) {
            // The calendar of some cultures has no such year. A message can have any date.
            return date?.ToString(wording.DateFormat, CultureInfo.InvariantCulture);
        }
    }

    /// <summary>Gets a name and address. A name that Exchange uses only inside of an organization is not shown.</summary>
    private static string? Describe(EmailAddress? address) {
        string? name = Clean(address?.DisplayName);
        string? mailbox = Clean(EmailSmtpAddress.Normalize(address));
        return mailbox == null ? name : name == null || string.Equals(name, mailbox, StringComparison.OrdinalIgnoreCase) ? mailbox : string.Concat(name, " <", mailbox, ">");
    }

    /// <summary>
    /// Makes a value one line that cannot change how the text around it is shown: without control characters, line separators and
    /// the marks that turn or isolate the writing direction.
    /// </summary>
    private static string? Clean(string? value) {
        if (string.IsNullOrWhiteSpace(value)) return null;
        var text = new StringBuilder(Math.Min(value!.Length, MaxValueCharacters));
        foreach (char character in value) {
            if (character is >= '\u202A' and <= '\u202E' or >= '\u2066' and <= '\u2069') continue;
            if (char.IsControl(character) || char.IsWhiteSpace(character)) {
                if (text.Length > 0 && text[text.Length - 1] != ' ') text.Append(' ');
            } else {
                text.Append(character);
            }
            if (text.Length > MaxValueCharacters) {
                text.Length = char.IsHighSurrogate(text[MaxValueCharacters - 1]) ? MaxValueCharacters - 1 : MaxValueCharacters;
                text.Append('\u2026');
                break;
            }
        }
        string result = text.ToString().Trim();
        return result.Length == 0 ? null : result;
    }
}
