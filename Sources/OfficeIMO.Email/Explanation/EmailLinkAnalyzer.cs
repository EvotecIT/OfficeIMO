namespace OfficeIMO.Email;

/// <summary>Checks links from the plain-text body and from an HTML inspector.</summary>
internal static class EmailLinkAnalyzer {
    private const EmailExplanationArea Area = EmailExplanationArea.Links;
    private const int MaxVisibleTextCharacters = 2000;

    // Endings of a single visible word that are taken as a host name. Two-letter country codes count too, except the ones
    // that are also common file extensions. A complete list of top-level domains would need constant updates, and a word
    // such as "invoice.pdf" must not count.
    private static readonly HashSet<string> HostEndings = new HashSet<string>(StringComparer.Ordinal) {
        "com", "net", "org", "edu", "gov", "mil", "int", "info", "biz", "name", "pro", "app", "dev", "cloud", "online", "site", "shop",
        "store", "xyz", "top", "club", "bank", "tech", "blog", "live", "news", "email", "support", "services", "finance", "money",
        "group", "world", "today", "life", "website", "space", "link", "click", "agency", "digital", "global", "solutions", "systems",
        "network", "company", "center", "academy", "expert", "jobs", "mobi", "travel", "health", "care", "legal", "law", "insurance",
        "icu", "vip", "win", "work", "page", "wiki", "cyou", "fun", "asia"
    };
    private static readonly HashSet<string> FileExtensions = new HashSet<string>(StringComparer.Ordinal) {
        "js", "cs", "ts", "rb", "gz", "db", "vb", "md", "py", "sh", "ps", "so", "7z", "bz", "xz", "rc"
    };
    private static readonly HashSet<string> ProductNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
        "asp.net", "ado.net", "vb.net", "ml.net"
    };
    private static readonly char[] Punctuation = {
        '(', ')', '<', '>', '[', ']', '{', '}', '"', '\'', '.', ',', ';', ':', '!', '?', '\u2026', '\u201C', '\u201D', '\u2018', '\u2019', '\u00AB', '\u00BB'
    };

    internal static int Analyze(EmailDocument document, EmailHtmlInspection? html, EmailExplanationOptions options,
        EmailFindingCollector findings, CancellationToken cancellationToken) {
        var observations = new Dictionary<string, Observation>(StringComparer.Ordinal);
        int count = 0;
        if (html != null) {
            foreach (EmailHtmlLink link in html.Links.Take(options.MaxLinks)) {
                cancellationToken.ThrowIfCancellationRequested();
                count++;
                Inspect(link.Target, link.Text, "body/html", observations, findings);
            }
            if (html.Links.Count > options.MaxLinks) findings.Gap(Area, "The HTML body has more links than the configured limit.");
        }
        string? text = document.Body.Text;
        if (text != null && text.Length > options.MaxBodyCharacters) {
            findings.Gap(Area, "The plain-text body is longer than the configured limit and was not checked.");
        } else if (document.Body.UndecodedText != null) {
            findings.Gap(Area, "The plain-text body could not be decoded and was not checked.");
        } else if (text != null) {
            if (document.Body.HasUndecodedText) findings.Gap(Area, "A part of the plain-text body could not be decoded and was not checked.");
            int textLinks = 0;
            foreach (string link in FindTextLinks(text)) {
                cancellationToken.ThrowIfCancellationRequested();
                if (textLinks++ >= options.MaxLinks) {
                    findings.Gap(Area, "The plain-text body has more links than the configured limit.");
                    break;
                }
                count++;
                Inspect(link, string.Empty, "body/text", observations, findings);
            }
        }
        foreach (Observation observation in observations.Values.OrderBy(item => item.Order)) {
            findings.Add(observation.Code, Area, observation.Severity, EmailFindingBasis.MessageContent, observation.Message, observation.Location,
                observation.Evidence.Concat(new (string, string?)[] {
                    ("occurrences", observation.Occurrences.ToString(CultureInfo.InvariantCulture))
                }).ToArray());
        }
        return count;
    }

    /// <summary>Reports an international or mixed-script host once, in the area it was found in.</summary>
    internal static void ReportInternationalHost(string host, EmailExplanationArea area, string location, string value, EmailFindingCollector findings) {
        if (DescribeInternationalHost(host, area) is not { } finding) return;
        findings.Add(finding.Code, area, finding.Severity, EmailFindingBasis.MessageContent, finding.Message, location,
            ("value", value), ("host", host), ("displayedAs", EmailHost.ToUnicode(host)), ("scripts", finding.Scripts));
    }

    private static (string Code, OfficeDiagnosticSeverity Severity, string Message, string? Scripts)? DescribeInternationalHost(
        string host, EmailExplanationArea area) {
        string unicode = EmailHost.ToUnicode(host);
        bool international = host.IndexOf("xn--", StringComparison.Ordinal) >= 0 || unicode.Any(character => character > 127);
        if (!international) return null;
        string prefix = area == EmailExplanationArea.Links ? "EMAIL_LINK_" : "EMAIL_SENDER_";
        string? scripts = EmailHost.FindMixedScripts(unicode);
        return scripts != null
            ? (prefix + "HOST_MIXED_SCRIPT", OfficeDiagnosticSeverity.Warning,
                "A host name mixes letters from different alphabets, which can make it look like another name.", scripts)
            : (prefix + "HOST_INTERNATIONAL", OfficeDiagnosticSeverity.Information,
                "A host name uses international characters (punycode). Some of them look like other letters.", null);
    }

    private static void Inspect(string target, string text, string location, Dictionary<string, Observation> observations,
        EmailFindingCollector findings) {
        if (target.Length > EmailHost.MaxLinkCharacters) {
            // The beginning alone can name another host than the whole link does.
            findings.Gap(Area, "Some links are too long to be checked.");
            return;
        }
        if (text.Length > MaxVisibleTextCharacters) {
            findings.Gap(Area, "Some link texts are too long to be checked completely.");
            text = text.Substring(0, MaxVisibleTextCharacters);
        }
        EmailLinkTarget? link = EmailLinkTarget.Parse(target);
        if (link == null) return;
        link = EmailLinkWrappers.Unwrap(target, link, out string? wrapper, out bool unread);
        if (unread) findings.Gap(Area, "Some links rewritten by a mail gateway could not be decoded, so where they lead was not checked.");
        string? shown = text.Length == 0 ? null : FindOtherHost(text, link.Host, wrapper);
        if (shown != null) {
            Observe("EMAIL_LINK_TEXT_HOST_DIFFERS", shown + "\n" + link.Host,
                EmailHost.AreRelated(shown, link.Host) || EmailHost.ShareParent(shown, link.Host) ? OfficeDiagnosticSeverity.Information : OfficeDiagnosticSeverity.Warning,
                "The visible text of a link names another host than the link opens.",
                ("text", EmailLinkTarget.Redact(text)), ("textHost", shown), ("target", link.Display), ("host", link.Host), ("wrappedBy", wrapper));
        }
        if (link.Scheme != "mailto" && EmailHost.IsIPAddress(link.Host)) {
            bool internalAddress = EmailHost.IsPrivateNetworkAddress(link.Host);
            Observe("EMAIL_LINK_IP_HOST", link.Host, internalAddress ? OfficeDiagnosticSeverity.Information : OfficeDiagnosticSeverity.Warning,
                internalAddress
                    ? "A link opens an address of a private network instead of a named host, as links to internal systems do."
                    : "A link opens an IP address instead of a named host.",
                ("target", link.Display), ("host", link.Host), ("wrappedBy", wrapper));
        }
        if (link.UserName != null) {
            Observe("EMAIL_LINK_CREDENTIALS", link.UserName + "\n" + link.Host, OfficeDiagnosticSeverity.Warning,
                "A link has a user name before the host. The part before the @ can look like the host, but the link opens the part after it.",
                ("target", link.Display), ("userName", link.UserName), ("host", link.Host));
        }
        if (DescribeInternationalHost(link.Host, Area) is { } finding) {
            Observe(finding.Code, link.Host, finding.Severity, finding.Message, ("target", link.Display), ("host", link.Host),
                ("displayedAs", EmailHost.ToUnicode(link.Host)), ("scripts", finding.Scripts));
        }

        void Observe(string code, string key, OfficeDiagnosticSeverity severity, string message, params (string, string?)[] evidence) {
            key = code + "\n" + key;
            if (observations.TryGetValue(key, out Observation? existing)) existing.Occurrences++;
            else observations.Add(key, new Observation(observations.Count, code, severity, message, location, evidence));
        }
    }

    /// <summary>
    /// Returns the first host the visible text names that is not the target host, with or without "www.". Text that names the
    /// service that wrapped the link is truthful too.
    /// </summary>
    private static string? FindOtherHost(string text, string targetHost, string? wrapper) {
        text = EmailLinkTarget.RemoveInvisible(text);
        string target = WithoutWww(targetHost);
        string? related = null;
        string[] words = text.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries);
        foreach (string word in words) {
            string? host = GetVisibleHost(TrimEnd(word.TrimStart(Punctuation)), words.Length > 1);
            if (host == null || WithoutWww(host).Equals(target, StringComparison.OrdinalIgnoreCase) ||
                wrapper != null && host.Equals(wrapper, StringComparison.OrdinalIgnoreCase)) continue;
            if (!EmailHost.AreRelated(host, targetHost)) return host;
            related ??= host;
        }
        return related;
    }

    private static string WithoutWww(string host) => host.StartsWith("www.", StringComparison.OrdinalIgnoreCase) ? host.Substring(4) : host;

    /// <summary>Removes punctuation after a link. A closing bracket belongs to the link when the link also opens it.</summary>
    private static string TrimEnd(string value) {
        int round = 0, square = 0, curly = 0;
        foreach (char character in value) {
            if (character == '(') round++;
            else if (character == ')') round--;
            else if (character == '[') square++;
            else if (character == ']') square--;
            else if (character == '{') curly++;
            else if (character == '}') curly--;
        }
        int end = value.Length;
        while (end > 0 && Array.IndexOf(Punctuation, value[end - 1]) >= 0) {
            char last = value[end - 1];
            if (last == ')' && round++ >= 0 || last == ']' && square++ >= 0 || last == '}' && curly++ >= 0) break;
            end--;
        }
        return value.Substring(0, end);
    }

    private static string? GetVisibleHost(string word, bool amongWords) {
        int scheme = word.IndexOf("://", StringComparison.Ordinal);
        if (scheme > 0) {
            int start = FindSchemeStart(word, scheme);
            string value = word.Substring(start);
            EmailLinkTarget? named = EmailLinkTarget.Parse(value);
            // A text that shows a wrapped link in full names its destination.
            return named == null ? null : EmailLinkWrappers.Unwrap(value, named, out _).Host;
        }
        if (word.IndexOf('.') < 0) return null;
        if (word.StartsWith("www.", StringComparison.OrdinalIgnoreCase)) return EmailLinkTarget.Parse("http://" + word)?.Host;
        int at = word.LastIndexOf('@');
        if (at > 0 && word.IndexOf('/') < 0) return EmailSmtpAddress.NormalizeValue(word) == null ? null : EmailHost.Normalize(word.Substring(at + 1));
        int end = word.IndexOfAny(new[] { '/', '?', '#', ':' });
        string host = end < 0 ? word : word.Substring(0, end);
        if (host.Length > 253 || ProductNames.Contains(host)) return null;
        string[] labels = host.Split('.');
        if (labels.Length < 2 || labels.Any(label => label.Length == 0 || !label.All(character => char.IsLetterOrDigit(character) || character == '-'))) return null;
        string ending = labels[labels.Length - 1].ToLowerInvariant();
        if (end < 0 && amongWords && JoinsSentences(labels, ending)) return null;
        bool known = HostEndings.Contains(ending) || ending.StartsWith("xn--", StringComparison.Ordinal) ||
            ending.Length == 2 && ending.All(character => character is >= 'a' and <= 'z') && !FileExtensions.Contains(ending) ||
            // An ending that looks like another one through letters of a second alphabet.
            EmailHost.FindMixedScripts(labels[labels.Length - 1]) != null;
        // A one-letter name before a country code is an abbreviation more often than a host.
        return known && labels[labels.Length - 2].Length > 1 ? EmailHost.Normalize(host) : null;
    }

    /// <summary>
    /// True for two words such as "hier.Es" in a longer text, where the space after a full stop is missing: the next word is
    /// capitalized and the word before is not. A name on its own, one with more dots or one with a longer ending is a host.
    /// </summary>
    private static bool JoinsSentences(string[] labels, string ending) =>
        labels.Length == 2 && ending.Length == 2 && char.IsUpper(labels[1][0]) && char.IsLower(labels[1][1]) && char.IsLower(labels[0][0]);

    private static IEnumerable<string> FindTextLinks(string text) {
        int position = 0;
        while (position < text.Length) {
            int scheme = text.IndexOf("://", position, StringComparison.Ordinal);
            if (scheme < 0) yield break;
            int start = Math.Max(position, FindSchemeStart(text, scheme));
            int end = scheme + 3;
            while (end < text.Length && !char.IsWhiteSpace(text[end]) && text[end] is not ('<' or '>' or '"')) end++;
            string link = text.Substring(start, end - start);
            if (link.StartsWith("http://", StringComparison.OrdinalIgnoreCase) || link.StartsWith("https://", StringComparison.OrdinalIgnoreCase) ||
                link.StartsWith("ftp://", StringComparison.OrdinalIgnoreCase)) yield return TrimEnd(link);
            position = end;
        }
    }

    private static int FindSchemeStart(string text, int schemeEnd) {
        int start = schemeEnd;
        while (start > 0 && schemeEnd - start < 5 && text[start - 1] is >= 'a' and <= 'z' or >= 'A' and <= 'Z') start--;
        return start;
    }

    private sealed class Observation {
        internal Observation(int order, string code, OfficeDiagnosticSeverity severity, string message, string location, (string, string?)[] evidence) {
            Order = order;
            Code = code;
            Severity = severity;
            Message = message;
            Location = location;
            Evidence = evidence;
        }

        internal int Order { get; }
        internal string Code { get; }
        internal OfficeDiagnosticSeverity Severity { get; }
        internal string Message { get; }
        internal string Location { get; }
        internal (string, string?)[] Evidence { get; }
        internal int Occurrences { get; set; } = 1;
    }
}
