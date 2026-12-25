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
        /// <summary>The elements calendar services write into a description. Other text between angle brackets is text.</summary>
        private static readonly Regex Markup = new Regex("<!--.*?-->|<!doctype[^>]*>|</?(?:a|abbr|address|article|b|big|blockquote|body|br|center|code|col|colgroup|dd|del|div|dl|dt|em|font|" +
            "footer|h[1-6]|head|header|hr|html|html-blob|i|img|ins|kbd|li|link|main|mark|meta|o:p|ol|p|pre|q|s|samp|section|small|span|strike|strong|style|sub|sup|table|tbody|td|tfoot|th|" +
            "thead|title|tr|tt|u|ul|var|wbr)(?:[\\s/][^<>]*)?>", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Singleline, MatchTimeout);

        private string? _heldText;

        /// <summary>What people can read or follow in the Outlook item.</summary>
        private string HeldText => _heldText ??= string.Concat(_stored.Body.Text, "\n", _stored.Body.Html == null ? null : WebUtility.HtmlDecode(_stored.Body.Html), "\n",
            _stored.Appointment?.Location);

        /// <summary>Tells whether the item has the whole link, and not only a longer one that begins with it.</summary>
        private bool IsLinkHeld(string link) {
            link = link.Trim();
            foreach (string scheme in new[] { "mailto:", "tel:" }) {
                if (link.StartsWith(scheme, StringComparison.OrdinalIgnoreCase)) link = link.Substring(scheme.Length);
            }
            link = link.TrimEnd('/');
            if (link.Length == 0) return true;
            string text = HeldText;
            for (int found = text.IndexOf(link, StringComparison.Ordinal); found >= 0; found = text.IndexOf(link, found + 1, StringComparison.Ordinal)) {
                int next = found + link.Length;
                // Punctuation belongs to a link when more of it follows, and to the sentence otherwise.
                while (next < text.Length && "/.,:;!?*&=#+$@~-_%|".IndexOf(text[next]) >= 0) next++;
                if (next == text.Length || !char.IsLetterOrDigit(text[next])) return true;
            }
            return false;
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
                    return AreTextLinksHeld(value);
                case "URL":
                case "CONFERENCE":
                    return value.Length == 0 || IsWholeLinkHeld(value);
                default:
                    return property.Name.StartsWith("X-", StringComparison.Ordinal) && (value.Length == 0 || IsWholeLinkHeld(value));
            }

            bool IsWholeLinkHeld(string link) => link.IndexOf("://", StringComparison.Ordinal) > 0 && (IsLinkHeld(link) || IsLinkHeld(Unescape(link)));
        }

        private bool AreTextLinksHeld(string text) => TextLink.Matches(text).Cast<Match>().All(match => IsLinkHeld(match.Value));
    }
}
