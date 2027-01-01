using OfficeIMO.Email;

namespace OfficeIMO.Reader.Email;

/// <summary>
/// Writes calendars and contacts for reading. The text holds the source lines without folding and quoted-printable encoding,
/// and the Markdown holds the decoded fields under a heading for each event, task or contact.
/// </summary>
internal static class EmailContentLineProjection {
    private const int NoHeading = 0;
    private static readonly Dictionary<string, string> Labels = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase) {
        ["FN"] = "Name", ["N"] = "Full name", ["ORG"] = "Organization", ["TEL"] = "Phone", ["ADR"] = "Address", ["BDAY"] = "Birthday",
        ["URL"] = "Web address", ["IMPP"] = "Instant messaging", ["TZ"] = "Time zone", ["GEO"] = "Position", ["LANG"] = "Language",
        ["DTSTART"] = "Start", ["DTEND"] = "End", ["DUE"] = "Due", ["RRULE"] = "Repeats", ["RDATE"] = "Also on", ["EXDATE"] = "Except on",
        ["FREEBUSY"] = "Busy", ["X-WR-CALNAME"] = "Calendar name", ["X-WR-CALDESC"] = "Calendar description", ["X-WR-TIMEZONE"] = "Time zone",
        ["X-ABLABEL"] = "Label", ["PERCENT-COMPLETE"] = "Percent complete", ["LAST-MODIFIED"] = "Changed", ["RECURRENCE-ID"] = "Replaces the occurrence on"
    };
    private static readonly HashSet<string> Technical = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
        "VERSION", "PRODID", "UID", "DTSTAMP", "REV", "SEQUENCE", "CALSCALE", "CLIENTPIDMAP"
    };
    private static readonly HashSet<string> Dates = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
        "DTSTART", "DTEND", "DUE", "COMPLETED", "CREATED", "LAST-MODIFIED", "RECURRENCE-ID", "EXDATE", "RDATE", "BDAY", "ANNIVERSARY"
    };

    /// <summary>A source line and the Markdown that stands for it, which is empty for technical lines.</summary>
    internal readonly struct Line {
        internal Line(string text, string markdown) { Text = text; Markdown = markdown; }
        internal string Text { get; }
        internal string Markdown { get; }
    }

    /// <summary>Projects calendars or contacts, whose encoded values are decoded in place. <paramref name="write"/> writes
    /// the source of the same document.</summary>
    internal static IReadOnlyList<Line> Create(IEnumerable<ContentLineComponent> roots, Func<string> write, CancellationToken cancellationToken) {
        var components = new Queue<(ContentLineComponent Component, int Level)>();
        foreach (ContentLineComponent root in roots) Collect(root, 1, components);
        // The Markdown of a value, when the source writes it differently.
        var decoded = new Dictionary<ContentLineProperty, string>();
        foreach ((ContentLineComponent component, _) in components) {
            cancellationToken.ThrowIfCancellationRequested();
            bool isLegacy = component.Name.Equals("VCARD", StringComparison.OrdinalIgnoreCase) && component.GetFirstProperty("VERSION")?.Value.Trim() == "2.1";
            foreach (ContentLineProperty property in component.Properties) {
                string value = VCardCodec.DecodeTransferEncoding(property, new List<EmailDiagnostic>(), component.Name, isLegacy);
                if (value != property.Value) decoded[property] = value;
            }
        }
        string ValueOf(ContentLineProperty property) => decoded.TryGetValue(property, out string? value) ? value : property.Value;

        string source = write().Replace("\r\n", "\n").Replace("\n ", string.Empty).Replace("\n\t", string.Empty);
        var lines = new List<Line>();
        var open = new Stack<(ContentLineComponent Component, int Level, ContentLineProperty? Title, int[] Next)>();
        foreach (string text in source.Split('\n')) {
            cancellationToken.ThrowIfCancellationRequested();
            if (text.Length == 0) continue;
            string markdown = string.Empty;
            if (text.StartsWith("BEGIN:", StringComparison.OrdinalIgnoreCase) && components.Count > 0) {
                (ContentLineComponent component, int level) = components.Dequeue();
                ContentLineProperty? title = TitleOf(component);
                open.Push((component, level, title, new int[1]));
                if (level != NoHeading) markdown = Heading(component, title == null ? null : Decode(ValueOf(title)), level);
            } else if (text.StartsWith("END:", StringComparison.OrdinalIgnoreCase) && open.Count > 0) {
                open.Pop();
            } else if (open.Count > 0) {
                (ContentLineComponent component, int level, ContentLineProperty? title, int[] next) = open.Peek();
                if (level != NoHeading && next[0] < component.Properties.Count && component.Properties[next[0]] is var property && !ReferenceEquals(property, title))
                    markdown = Field(property, ValueOf(property));
                next[0]++;
            }
            lines.Add(new Line(text + "\n", markdown));
        }
        return lines;
    }

    // The source lists the properties of a component before the components inside it. Time zone rules stay in the text only.
    private static void Collect(ContentLineComponent component, int level, Queue<(ContentLineComponent, int)> components) {
        if (string.Equals(component.Name, "VTIMEZONE", StringComparison.OrdinalIgnoreCase)) level = NoHeading;
        components.Enqueue((component, level));
        foreach (ContentLineComponent child in component.Components) Collect(child, level == NoHeading ? NoHeading : level + 1, components);
    }

    private static string Heading(ContentLineComponent component, string? title, int level) {
        string kind = component.Name.ToUpperInvariant() switch {
            "VCARD" => "Contact", "VCALENDAR" => "Calendar", "VEVENT" => "Event", "VTODO" => "Task", "VJOURNAL" => "Journal entry",
            "VFREEBUSY" => "Busy times", "VALARM" => "Reminder", _ => Label(component.Name)
        };
        title = title?.Replace('\n', ' ').Trim();
        string text = string.IsNullOrEmpty(title) ? kind : kind == "Contact" ? title! : kind + ": " + title;
        return "\n" + new string('#', Math.Min(6, level + 1)) + " " + Escape(text) + "\n\n";
    }

    private static ContentLineProperty? TitleOf(ContentLineComponent component) => component.Name.ToUpperInvariant() switch {
        "VCARD" => component.GetFirstProperty("FN"),
        "VCALENDAR" => component.GetFirstProperty("X-WR-CALNAME"),
        "VALARM" => null,
        _ => component.GetFirstProperty("SUMMARY")
    };

    private static string Field(ContentLineProperty property, string source) {
        if (Technical.Contains(property.Name)) return string.Empty;
        string value = Value(property, source).Trim();
        if (value.Length == 0) return string.Empty;
        string types = string.Join(", ", property.Parameters
            .Where(static parameter => parameter.Values.Count == 0 || string.Equals(parameter.Name, "TYPE", StringComparison.OrdinalIgnoreCase))
            .SelectMany(static parameter => parameter.Values.Count == 0 ? new[] { parameter.Name } : parameter.Values.ToArray())
            .Where(static type => type.ToUpperInvariant() is not ("PREF" or "INTERNET" or "VOICE" or "BASE64" or "JPEG" or "PNG"))
            .Select(static type => type.ToLowerInvariant()).Distinct());
        string label = Label(property.Name) + (types.Length == 0 ? string.Empty : " (" + types + ")");
        return "- **" + Escape(label) + ":** " + Escape(value).Replace("\n", "  \n  ") + "\n";
    }

    private static string Value(ContentLineProperty property, string value) {
        string name = property.Name.ToUpperInvariant();
        if (IsBinary(property)) return "(embedded data, " + property.Value.Length.ToString("N0", CultureInfo.InvariantCulture) + " characters)";
        switch (name) {
            case "N": {
                List<string> parts = ContentLineText.Split(value, ';');
                // Family, given, additional, prefix, suffix.
                return string.Join(" ", new[] { 3, 1, 2, 0, 4 }.Where(index => index < parts.Count).Select(index => parts[index].Trim()).Where(static part => part.Length > 0));
            }
            case "ADR" or "ORG" or "GEO":
                return string.Join(", ", ContentLineText.Split(value, ';').Select(static part => part.Trim()).Where(static part => part.Length > 0));
            case "CATEGORIES" or "RESOURCES" or "NICKNAME":
                return string.Join(", ", ContentLineText.Split(value, ','));
            case "ORGANIZER" or "ATTENDEE":
                return Participant(property);
        }
        if (!Dates.Contains(name)) return Decode(value);
        string? zone = property.GetParameter("TZID")?.Values.FirstOrDefault();
        return string.Join(", ", property.Value.Split(',').Select(FormatDate)) + (string.IsNullOrEmpty(zone) ? string.Empty : " (" + zone + ")");
    }

    private static string Participant(ContentLineProperty property) {
        string address = property.Value.StartsWith("mailto:", StringComparison.OrdinalIgnoreCase) ? property.Value.Substring(7) : property.Value;
        string? name = property.GetParameter("CN")?.Values.FirstOrDefault();
        string? status = property.GetParameter("PARTSTAT")?.Values.FirstOrDefault();
        return (string.IsNullOrWhiteSpace(name) || string.Equals(name, address, StringComparison.OrdinalIgnoreCase) ? address : name + " <" + address + ">") +
            (string.IsNullOrEmpty(status) ? string.Empty : ", " + status!.ToLowerInvariant().Replace('-', ' '));
    }

    private static bool IsBinary(ContentLineProperty property) =>
        property.Value.StartsWith("data:", StringComparison.OrdinalIgnoreCase) && property.Value.IndexOf(";base64,", StringComparison.OrdinalIgnoreCase) > 0 ||
        property.Parameters.Any(static parameter => parameter.Values.Count == 0 && string.Equals(parameter.Name, "BASE64", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(parameter.Name, "ENCODING", StringComparison.OrdinalIgnoreCase) && parameter.Values.Any(static value => value.ToUpperInvariant() is "B" or "BASE64"));

    private static string Decode(string value) => ContentLineText.Unescape(value, escapedColon: true);

    private static string FormatDate(string value) {
        string text = value.Trim();
        bool utc = text.EndsWith("Z", StringComparison.OrdinalIgnoreCase);
        if (DateTime.TryParseExact(text, new[] { "yyyyMMdd", "yyyy-MM-dd" }, CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTime date))
            return date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
        if (DateTime.TryParseExact(utc ? text.Substring(0, text.Length - 1) : text, "yyyyMMdd'T'HHmmss", CultureInfo.InvariantCulture, DateTimeStyles.None, out date))
            return date.ToString(date.Second == 0 ? "yyyy-MM-dd HH:mm" : "yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture) + (utc ? " UTC" : string.Empty);
        return text;
    }

    private static string Label(string name) {
        if (Labels.TryGetValue(name, out string? label)) return label;
        string text = (name.StartsWith("X-", StringComparison.OrdinalIgnoreCase) ? name.Substring(2) : name).Replace('-', ' ').ToLowerInvariant();
        return text.Length == 0 ? name : char.ToUpperInvariant(text[0]) + text.Substring(1);
    }

    private static string Escape(string value) => EmailAddressBookReaderProjection.EscapeMarkdown(value).Replace("`", "\\`");
}
