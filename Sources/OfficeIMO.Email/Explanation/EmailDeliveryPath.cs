namespace OfficeIMO.Email;

/// <summary>
/// Delivery path stated by the Received header fields, oldest hop first. Only the hops added by servers you trust are
/// reliable; a sender can put any older ones into the message.
/// </summary>
public sealed class EmailDeliveryPath {
    internal EmailDeliveryPath(IReadOnlyList<EmailDeliveryHop> hops, TimeSpan? submissionDelay, TimeSpan? totalDuration, bool isTruncated) {
        Hops = hops;
        SubmissionDelay = submissionDelay;
        TotalDuration = totalDuration;
        WasTruncated = isTruncated;
    }

    /// <summary>Hops, oldest first.</summary>
    public IReadOnlyList<EmailDeliveryHop> Hops { get; }

    /// <summary>Time from the message Date to the first dated hop; null when either is missing. Negative when they contradict.</summary>
    public TimeSpan? SubmissionDelay { get; }

    /// <summary>Time from the first to the last dated hop; null with fewer than two. Negative when the dates contradict.</summary>
    public TimeSpan? TotalDuration { get; }

    /// <summary>True when the message has more Received fields than the configured limit. The oldest ones are left out.</summary>
    public bool WasTruncated { get; }
}

/// <summary>One server that handled a message, as its Received header field states it.</summary>
public sealed class EmailDeliveryHop {
    internal EmailDeliveryHop(int index, int headerIndex) {
        Index = index;
        HeaderIndex = headerIndex;
    }

    /// <summary>Position in the path; zero is the oldest hop.</summary>
    public int Index { get; }

    /// <summary>Position among all header fields of the message, top first.</summary>
    public int HeaderIndex { get; }

    /// <summary>Name the sending server gave (<c>from</c>).</summary>
    public string? From { get; internal set; }

    /// <summary>What the receiving server noted about the sending one, usually its looked-up name and IP address.</summary>
    public string? FromDetails { get; internal set; }

    /// <summary>Receiving server (<c>by</c>).</summary>
    public string? By { get; internal set; }

    /// <summary>Protocol (<c>with</c>), such as <c>ESMTPS</c>.</summary>
    public string? Protocol { get; internal set; }

    /// <summary>Queue identifier at the receiving server (<c>id</c>).</summary>
    public string? Id { get; internal set; }

    /// <summary>Recipient (<c>for</c>), without angle brackets.</summary>
    public string? For { get; internal set; }

    /// <summary>Date text as written; null when the field has none.</summary>
    public string? DateText { get; internal set; }

    /// <summary>Parsed date; null when it is missing or malformed.</summary>
    public DateTimeOffset? Date { get; internal set; }

    /// <summary>True when the date names an unknown time zone and was read as UTC.</summary>
    public bool HasUnknownTimeZone { get; internal set; }

    /// <summary>
    /// Time since the closest older hop with a date, named by <see cref="DelayFromHopIndex"/>; null when there is none. It is
    /// negative when the servers' clocks or the header fields contradict each other.
    /// </summary>
    public TimeSpan? Delay { get; internal set; }

    /// <summary>Index of the hop <see cref="Delay"/> is measured from.</summary>
    public int? DelayFromHopIndex { get; internal set; }
}

internal static class EmailDeliveryAnalyzer {
    private const int MaxFieldCharacters = 16384;
    private const int MaxValueCharacters = 1000;

    internal static EmailDeliveryPath Analyze(EmailDocument document, EmailExplanationOptions options, EmailFindingCollector findings) {
        const EmailExplanationArea area = EmailExplanationArea.Delivery;
        var received = new List<(int Index, string Value)>();
        bool truncated = false;
        for (int index = 0; index < document.Headers.Count; index++) {
            EmailHeader header = document.Headers[index];
            if (!header.Name.Equals("Received", StringComparison.OrdinalIgnoreCase)) continue;
            if (received.Count >= options.MaxDeliveryHops) {
                truncated = true;
                break;
            }
            received.Add((index, header.RawValue ?? header.Value));
        }
        if (truncated) findings.Gap(area, "The message has more Received header fields than the configured limit; the oldest were not read.");
        if (received.Count == 0) {
            findings.Information("EMAIL_DELIVERY_NO_PATH", area, EmailFindingBasis.MessageContent,
                "The message has no Received header fields, so it does not show how it was delivered. Drafts and sent copies look like this too.",
                "headers");
        }

        received.Reverse();
        var hops = new List<EmailDeliveryHop>(received.Count);
        EmailDeliveryHop? lastDated = null;
        EmailDeliveryHop? firstDated = null;
        foreach ((int headerIndex, string value) in received) {
            EmailDeliveryHop hop = Parse(value, hops.Count, headerIndex);
            hops.Add(hop);
            bool shortened = value.Length > MaxFieldCharacters;
            if (shortened) findings.Gap(area, "A Received header field is too long to be read completely.");
            string location = "headers/received[" + hop.Index.ToString(CultureInfo.InvariantCulture) + "]";
            if (hop.Date == null) {
                if (shortened) continue;
                findings.Information(hop.DateText == null ? "EMAIL_DELIVERY_DATE_MISSING" : "EMAIL_DELIVERY_DATE_INVALID", area,
                    EmailFindingBasis.MessageContent,
                    hop.DateText == null
                        ? "A server did not record when it received the message, so the delay at this hop is unknown."
                        : "A server recorded a date that cannot be read, so the delay at this hop is unknown.",
                    location, ("by", hop.By), ("date", hop.DateText));
                continue;
            }
            if (lastDated != null) {
                hop.Delay = hop.Date.Value - lastDated.Date!.Value;
                hop.DelayFromHopIndex = lastDated.Index;
                if (hop.Delay.Value < -options.Authentication.AllowedClockSkew) {
                    findings.Information("EMAIL_DELIVERY_DATE_ORDER", area, EmailFindingBasis.MessageContent,
                        "This hop is dated earlier than the hop before it. A wrong clock or an added header field can cause this.",
                        location, ("from", lastDated.By), ("by", hop.By), ("earlierDate", Format(lastDated.Date.Value)),
                        ("date", Format(hop.Date.Value)));
                } else if (hop.Delay.Value >= options.SlowHopThreshold) {
                    findings.Information("EMAIL_DELIVERY_SLOW_HOP", area, EmailFindingBasis.MessageContent,
                        "The message waited a long time before it reached this server.",
                        location, ("from", lastDated.By), ("by", hop.By), ("delay", hop.Delay.Value.ToString("c", CultureInfo.InvariantCulture)));
                }
            }
            firstDated ??= hop;
            lastDated = hop;
        }
        return new EmailDeliveryPath(hops,
            document.Date != null && firstDated != null ? firstDated.Date - document.Date : null,
            firstDated != null && !ReferenceEquals(firstDated, lastDated) ? lastDated!.Date - firstDated.Date : null,
            truncated);
    }

    private static string Format(DateTimeOffset date) => date.ToString("yyyy-MM-ddTHH:mm:sszzz", CultureInfo.InvariantCulture);

    // Received = *received-token ";" date-time (RFC 5321 section 4.4). A token is a keyword with a value, in any order in
    // practice, and comments can stand anywhere.
    private static EmailDeliveryHop Parse(string value, int index, int headerIndex) {
        var hop = new EmailDeliveryHop(index, headerIndex);
        bool shortened = value.Length > MaxFieldCharacters;
        if (shortened) value = value.Substring(0, MaxFieldCharacters);
        var clauses = new Dictionary<string, StringBuilder>(StringComparer.OrdinalIgnoreCase);
        StringBuilder? current = null;
        StringBuilder? fromDetails = null;
        bool inFrom = false;
        int separator = -1;
        int position = 0;
        while (position < value.Length) {
            char character = value[position];
            if (char.IsWhiteSpace(character)) {
                position++;
                continue;
            }
            if (character == ';') {
                separator = position++;
                continue;
            }
            int start = position;
            if (character == '(') {
                position = SkipComment(value, position);
                if (inFrom && fromDetails == null) {
                    string comment = value.Substring(start + 1, position - start - 1);
                    if (comment.EndsWith(")", StringComparison.Ordinal)) comment = comment.Substring(0, comment.Length - 1);
                    fromDetails = new StringBuilder(comment.Trim());
                }
                continue;
            }
            while (position < value.Length && !char.IsWhiteSpace(value[position]) && value[position] is not (';' or '(')) position++;
            string token = value.Substring(start, position - start);
            if (token.ToLowerInvariant() is "from" or "by" or "via" or "with" or "id" or "for" && !clauses.ContainsKey(token)) {
                current = new StringBuilder();
                clauses.Add(token, current);
                inFrom = token.Equals("from", StringComparison.OrdinalIgnoreCase);
                // The date is last, so a semicolon before another keyword did not introduce it.
                separator = -1;
            } else if (current != null && separator < 0) {
                if (current.Length > 0) current.Append(' ');
                current.Append(token);
            }
        }

        hop.From = Value("from");
        hop.FromDetails = Clip(fromDetails?.ToString());
        hop.By = Value("by");
        hop.Protocol = Value("with");
        hop.Id = MimeParser.TrimAngleBrackets(Value("id"));
        hop.For = MimeParser.TrimAngleBrackets(Value("for"));
        // An unclosed comment hides the separator, but the date usually still follows the last semicolon.
        if (separator < 0) separator = value.LastIndexOf(';');
        // The date is last, so the beginning of a field does not hold it.
        if (separator >= 0 && !shortened) {
            string date = value.Substring(separator + 1).Trim();
            if (date.Length > 0) {
                hop.DateText = Clip(date);
                if (MimeDateParser.TryParse(date, out DateTimeOffset parsed, out bool unknownZone)) {
                    hop.Date = parsed;
                    hop.HasUnknownTimeZone = unknownZone;
                }
            }
        }
        return hop;

        string? Value(string name) => clauses.TryGetValue(name, out StringBuilder? clause) && clause.Length > 0 ? Clip(clause.ToString()) : null;
    }

    private static string? Clip(string? value) => value == null || value.Length <= MaxValueCharacters ? value : value.Substring(0, MaxValueCharacters);

    private static int SkipComment(string value, int position) {
        int depth = 0;
        for (; position < value.Length; position++) {
            switch (value[position]) {
                case '\\':
                    position++;
                    break;
                case '(':
                    depth++;
                    break;
                case ')':
                    if (--depth == 0) return position + 1;
                    break;
            }
        }
        return value.Length;
    }
}
