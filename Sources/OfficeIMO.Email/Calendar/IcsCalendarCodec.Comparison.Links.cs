using System.Net;
using System.Text.RegularExpressions;
using OfficeIMO.Email.Store;

namespace OfficeIMO.Email;

internal static partial class IcsCalendarCodec {
    private sealed partial class CalendarComparison {
        private static readonly TimeSpan MatchTimeout = TimeSpan.FromSeconds(1);
        private static readonly Regex MarkupLink = new Regex("\\b(?:href|src)\\s*=\\s*(?:\"([^\"]*)\"|'([^']*)'|([^\\s\"'>]+))",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, MatchTimeout);
        private static readonly Regex TextLink = new Regex("\\b[a-z][a-z0-9+.-]{0,30}://[^\\s\"'<>\\\\]+", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, MatchTimeout);
        private static readonly Regex Escape = new Regex("\\\\(?:u([0-9a-f]{4})|.)", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Singleline, MatchTimeout);
        /// <summary>The elements calendar services write into a description. Other text between angle brackets is text.</summary>
        private static readonly Regex Markup = new Regex("<!--.*?-->|<!doctype[^>]*>|</?(?:a|abbr|address|article|b|big|blockquote|body|br|center|code|col|colgroup|dd|del|div|dl|dt|em|font|" +
            "footer|h[1-6]|head|header|hr|html|html-blob|i|img|ins|kbd|li|link|main|mark|meta|o:p|ol|p|pre|q|s|samp|section|small|span|strike|strong|style|sub|sup|table|tbody|td|tfoot|th|" +
            "thead|title|tr|tt|u|ul|var|wbr)(?:[\\s/][^<>]*)?>", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Singleline, MatchTimeout);

        private string? _heldText;
        private readonly Dictionary<string, bool> _heldLinks = new Dictionary<string, bool>(StringComparer.Ordinal);

        /// <summary>What people can read or follow in the Outlook item.</summary>
        private string HeldText => _heldText ??= string.Concat(_stored.Body.Text, "\n", _stored.Body.Html == null ? null : WebUtility.HtmlDecode(_stored.Body.Html), "\n",
            _stored.Appointment?.Location);

        private bool IsLinkHeld(string link) {
            if (!_heldLinks.TryGetValue(link, out bool isHeld)) _heldLinks.Add(link, isHeld = IsLinkIn(HeldText, link));
            return isHeld;
        }

        /// <summary>Tells whether a text has the whole link, and not only a longer one that begins with it or has it as a value.</summary>
        internal static bool IsLinkIn(string text, string link) {
            link = link.Trim();
            int length = link.Length;
            foreach (string scheme in new[] { "mailto:", "tel:" }) {
                if (link.StartsWith(scheme, StringComparison.OrdinalIgnoreCase)) link = link.Substring(scheme.Length);
            }
            if (link.Length == 0) return true;
            bool hasScheme = link.Length == length;
            // Only the address of a whole site is the same with and without the slash at its end.
            int host = link.IndexOf("://", StringComparison.Ordinal) + 3;
            int path = host > 2 && host < link.Length ? link.IndexOfAny(new[] { '/', '?', '#' }, host) : 0;
            bool isSite = path < 0 || path > host && path == link.Length - 1 && link[path] == '/';
            if (isSite) link = link.TrimEnd('/');
            // What a match is in is read once for all of them, because a text can have a link very often.
            int read = 0, address = -1, punctuation = 0;
            for (int found = text.IndexOf(link, StringComparison.Ordinal); found >= 0; found = text.IndexOf(link, found + 1, StringComparison.Ordinal)) {
                char previous = found == 0 ? ' ' : text[found - 1];
                // The name in front of a mail address belongs to it.
                if (!hasScheme && (char.IsLetterOrDigit(previous) || ".-_".IndexOf(previous) >= 0) || "=/?&#".IndexOf(previous) >= 0 && IsInsideLink(found)) continue;
                int next = found + link.Length;
                if (isSite && next < text.Length && text[next] == '/') next++;
                // Punctuation belongs to a link when more of it follows, and to the sentence otherwise.
                next = Math.Max(next, punctuation);
                while (next < text.Length && ".,:;!?*~_|".IndexOf(text[next]) >= 0) next++;
                punctuation = next;
                if (next == text.Length || !char.IsLetterOrDigit(text[next]) && "/&=#+$@-%".IndexOf(text[next]) < 0) return true;
            }
            return false;

            bool IsInsideLink(int start) {
                for (; read < start; read++) {
                    if (char.IsWhiteSpace(text[read]) || "\"'<>".IndexOf(text[read]) >= 0) address = -1;
                    else if (address < 0 && text[read] == ':' && string.CompareOrdinal(text, read, "://", 0, 3) == 0) address = read + 3;
                }
                return address >= 0 && address <= start;
            }
        }

        private bool AreMarkupLinksHeld(string html) => MarkupLink.Matches(html).Cast<Match>()
            .Select(match => WebUtility.HtmlDecode(match.Groups[1].Value + match.Groups[2].Value + match.Groups[3].Value).Trim())
            .All(link => link.StartsWith("#", StringComparison.Ordinal) || IsLinkHeld(link));

        /// <summary>
        /// Tells whether a description with markup says what the text of the message does. Google writes the one into the calendar
        /// and the other into the message.
        /// </summary>
        private bool IsMarkupHeld(string description, string text) => Markup.IsMatch(description) && Markup.Replace(description, " ").IndexOf('<') < 0 &&
            ContainsText(text, EmailStoreSearchText.HtmlToText(description, int.MaxValue)) && AreMarkupLinksHeld(description);

        /// <summary>
        /// Services add the link to an online meeting as a property of its own and also in the text people read, or leave it empty.
        /// </summary>
        private bool IsRepeatedLink(IcsProperty property, IReadOnlyList<IcsProperty> properties) {
            string value = property.Value.Trim();
            switch (property.Name) {
                case "X-MICROSOFT-ONLINEMEETINGCONFLINK":
                    // The address Skype for Business used for the meeting that the link opens.
                    return value.Length == 0 || new[] { "X-MICROSOFT-SKYPETEAMSMEETINGURL", "X-MICROSOFT-ONLINEMEETINGEXTERNALLINK" }
                        .Any(name => GetValue(properties, name)?.Trim() is { Length: > 0 } link && IsWholeLinkHeld(link));
                case "X-MICROSOFT-ONLINEMEETINGINFORMATION":
                    return AreMeetingLinksHeld(value);
                case "URL":
                case "CONFERENCE":
                    return value.Length == 0 || IsWholeLinkHeld(value);
                default:
                    return property.Name.StartsWith("X-", StringComparison.Ordinal) && (value.Length == 0 || IsWholeLinkHeld(value));
            }

            bool IsWholeLinkHeld(string link) => link.IndexOf("://", StringComparison.Ordinal) > 0 && (IsLinkHeld(link) || IsLinkHeld(Unescape(link)));
        }

        /// <summary>Finds the links of a property that is about the meeting as a whole and not a part of its description.</summary>
        internal static IEnumerable<string> FindLinks(IcsProperty property) {
            string value = Unescape(property.Value).Trim();
            if (value.Length == 0) return Array.Empty<string>();
            switch (property.Name) {
                case "URL":
                case "CONFERENCE":
                    return new[] { value };
                case "X-MICROSOFT-ONLINEMEETINGINFORMATION":
                    return TextLink.Matches(DecodeMeetingInformation(property.Value)).Cast<Match>().Select(match => match.Value);
                default:
                    return (property.Name == "ATTACH" || property.Name.StartsWith("X-", StringComparison.Ordinal)) &&
                        TextLink.Match(value) is { Success: true } link && link.Length == value.Length ? new[] { value } : Array.Empty<string>();
            }
        }

        /// <summary>
        /// The property holds JSON inside of iCalendar text, and services escape it for one of them or for both. Anything else is
        /// not understood, so it counts as lost.
        /// </summary>
        private bool AreMeetingLinksHeld(string value) {
            value = DecodeMeetingInformation(value);
            return value.Length == 0 || value[0] == '{' && value[value.Length - 1] == '}' && AreTextLinksHeld(value);
        }

        private static string DecodeMeetingInformation(string value) {
            for (int pass = 0; pass < 3 && value.IndexOf('\\') >= 0; pass++) value = Escape.Replace(value, Decode);
            return value.Trim();

            static string Decode(Match match) => match.Groups[1].Success
                ? ((char)int.Parse(match.Groups[1].Value, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture)).ToString()
                : match.Value[1] is 'n' or 'N' or 'r' or 't' ? " " : match.Value.Substring(1);
        }

        private bool AreTextLinksHeld(string text) => TextLink.Matches(text).Cast<Match>().All(match => IsLinkHeld(match.Value));
    }
}
