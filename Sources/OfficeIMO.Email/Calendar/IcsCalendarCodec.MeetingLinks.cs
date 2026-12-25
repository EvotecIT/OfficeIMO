using System.Net;
using System.Text.RegularExpressions;
using OfficeIMO.Email.Store;

namespace OfficeIMO.Email;

/// <summary>Finds the link to join an online meeting and keeps it when the meeting changes.</summary>
internal static partial class IcsCalendarCodec {
    private const string TeamsLinkProperty = "X-MICROSOFT-SKYPETEAMSMEETINGURL";
    private const string OnlineMeetingLinkProperty = "X-MICROSOFT-ONLINEMEETINGEXTERNALLINK";

    /// <summary>The properties services write the link to join into, the most specific first.</summary>
    private static readonly string[] JoinLinkProperties = {
        TeamsLinkProperty, OnlineMeetingLinkProperty, "CONFERENCE", "X-GOOGLE-CONFERENCE", "X-MICROSOFT-ONLINEMEETINGINFORMATION", "X-MS-OLK-NETSHOWURL"
    };

    // Exchange keeps the two properties of the calendar under these names. The specifications do not list them.
    private static readonly MapiPropertyKey<string> TeamsLink =
        new MapiPropertyKey<string>("SkypeTeamsMeetingUrl", MapiPropertySets.PublicStrings, "SkypeTeamsMeetingUrl", MapiPropertyType.Unicode, MapiPropertyType.String8);
    private static readonly MapiPropertyKey<string> OnlineMeetingLink =
        new MapiPropertyKey<string>("OnlineMeetingExternalLink", MapiPropertySets.PublicStrings, "OnlineMeetingExternalLink", MapiPropertyType.Unicode, MapiPropertyType.String8);
    // MS-OXOCAL 2.2.1.56.3 and 2.2.1.56.8: the link is valid for the types 1 and 2.
    private static readonly MapiPropertyKey<int> ConferencingType =
        new MapiPropertyKey<int>("PidLidConferencingType", MapiPropertySets.Appointment, 0x8241, MapiPropertyType.Integer32);
    private static readonly MapiPropertyKey<string> NetShowLink =
        new MapiPropertyKey<string>("PidLidNetShowUrl", MapiPropertySets.Appointment, 0x8248, MapiPropertyType.Unicode, MapiPropertyType.String8);

    private static readonly Regex AnyLink = new Regex("\\b(?:[a-z][a-z0-9+.-]{0,30}://[^\\s\"'<>\\\\]+|tel:\\+?[0-9][0-9().,;#*-]+)",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(10));
    private static readonly Regex Anchor = new Regex("\\bhref\\s*=\\s*(?:\"([^\"]*)\"|'([^']*)'|([^\\s\"'>]+))",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(10));
    private static readonly Regex TeamsAddress = new Regex("^https://(?:[a-z0-9-]+\\.)*teams\\.(?:microsoft\\.com|microsoft\\.us|live\\.com)/(?:l/meetup-join|meet)/",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));
    /// <summary>
    /// Only used when neither the calendar nor Outlook's properties say which link is the one to join, as in a message made in
    /// code. The list has the services most invitations come from, and the part of the path that only their join links have, so
    /// a link to a recording, a chat or a help page is not taken for one. A link of another service stays when it is declared,
    /// and is reported otherwise.
    /// </summary>
    private static readonly Regex OtherMeetingAddress = new Regex("^https://(?:(?:[a-z0-9-]+\\.)*(?:zoom\\.us|zoomgov\\.com)/(?:j|w|my)/|meet\\.google\\.com/[a-z]{3}-[a-z]{4}-[a-z]{3}" +
        "|(?:[a-z0-9-]+\\.)+webex\\.com/(?:meet/|join/|[^?#]*/j\\.php\\?MTID=))", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));

    private static bool IsMeetingAddress(string link) => TeamsAddress.IsMatch(link) || OtherMeetingAddress.IsMatch(link);

    /// <summary>Gets the link to join that the calendar or Outlook's properties of an item declare.</summary>
    internal static string? GetOnlineMeetingLink(EmailDocument document) {
        if (document.OnlineMeetingLink is { } own) {
            // The text of a draft can be changed to another meeting. The one people read counts then.
            string text = GetReadableText(document);
            return CalendarComparison.IsLinkIn(text, own) || !FindLinks(document.Body.Text, document.Body.Html).Concat(FindLinks(document.Appointment?.Location, null)).Any(IsMeetingAddress) ? own : null;
        }
        string? link = Read(TeamsLink) ?? Read(OnlineMeetingLink);
        return link ?? (document.Mapi.GetNullableValue(ConferencingType) is 1 or 2 ? Read(NetShowLink) : null);

        string? Read(MapiPropertyKey<string> key) => document.Mapi.GetValueOrDefault(key)?.Trim() is { } value && IsWebAddress(value) ? value : null;
    }

    /// <summary>Tells whether a property has the link that the calendar of the item is written with.</summary>
    internal static bool IsOnlineMeetingLink(EmailDocument document, MapiNamedProperty name, object? value) =>
        (TeamsLink.Name!.Equals(name) || OnlineMeetingLink.Name!.Equals(name) || NetShowLink.Name!.Equals(name)) &&
        value is string link && link.Trim() == GetOnlineMeetingLink(document);

    private static bool IsWebAddress(string value) => AnyLink.Match(value) is { Success: true } match && match.Length == value.Length &&
        (value.StartsWith("https://", StringComparison.OrdinalIgnoreCase) || value.StartsWith("http://", StringComparison.OrdinalIgnoreCase));

    private static string? FindOnlineMeetingLink(IReadOnlyList<IcsProperty> properties) {
        try {
            return JoinLinkProperties.SelectMany(name => properties.Where(property => property.Name == name)).SelectMany(CalendarComparison.FindLinks).FirstOrDefault(IsWebAddress);
        } catch (RegexMatchTimeoutException) {
            // An item can be read without it.
            return null;
        }
    }

    private static void WriteOnlineMeetingLink(EmailContentLineOutput output, EmailDocument document) {
        if (GetOnlineMeetingLink(document) is { } link) AppendText(output, TeamsAddress.IsMatch(link) ? TeamsLinkProperty : OnlineMeetingLinkProperty, link);
    }

    /// <summary>Stores the link of an item that was not read from Outlook's format, where Outlook has it.</summary>
    internal static void SetOnlineMeetingLink(MsgPropertyBuilder properties, EmailDocument document) {
        if (document.OnlineMeetingLink != null && GetOnlineMeetingLink(document) is { } link) properties.Set(TeamsAddress.IsMatch(link) ? TeamsLink : OnlineMeetingLink, link);
    }

    private static string GetReadableText(EmailDocument document) =>
        string.Concat(document.Body.Text, "\n", document.Body.Html == null ? null : WebUtility.HtmlDecode(document.Body.Html), "\n", document.Appointment?.Location);

    private static IEnumerable<string> FindLinks(string? text, string? html) {
        IEnumerable<string> links = AnyLink.Matches(text ?? string.Empty).Cast<Match>().Select(match => TrimSentence(match.Value));
        return html == null ? links : links.Concat(Anchor.Matches(html).Cast<Match>()
            .Select(match => WebUtility.HtmlDecode(match.Groups[1].Value + match.Groups[2].Value + match.Groups[3].Value).Trim())
            .Where(link => AnyLink.IsMatch(link) && !MailMergeUrl.HasUnsafeScheme(link, allowImageData: false)));

        // What follows a link in a sentence matches too.
        static string TrimSentence(string link) {
            for (int length; ; link = link.Substring(0, length)) {
                length = link.TrimEnd('.', ',', ':', ';', '!', '?').Length;
                if (length == link.Length && (link[length - 1] == ')' && link.IndexOf('(') < 0 || link[length - 1] == ']' && link.IndexOf('[') < 0)) length--;
                if (length == link.Length) return link;
            }
        }
    }

    /// <summary>
    /// Adds the links of the meeting that the draft of an update does not have: those the calendar has outside of its description,
    /// because an appointment has no other place for them, and the one to join when a new text replaced it. A new text that has
    /// another link to join replaces the old one.
    /// </summary>
    /// <returns>What the update leaves out: names of calendar properties, and links that went with the old description.</returns>
    internal static IReadOnlyList<string> KeepMeetingLinks(EmailDocument request, CalendarItem? item, string? newText, EmailDocument draft) {
        var links = new List<string>();
        var joinLinks = new List<string>();
        var kept = new HashSet<string>(StringComparer.Ordinal);
        var others = new HashSet<string>(StringComparer.Ordinal);
        foreach (IcsProperty property in item?.Properties ?? Array.Empty<IcsProperty>()) {
            string[] found = CalendarComparison.FindLinks(property).Where(link => !MailMergeUrl.HasUnsafeScheme(link, allowImageData: false)).ToArray();
            (found.Length > 0 ? kept : others).Add(property.Name);
            links.AddRange(found);
            joinLinks.AddRange(found.Where(link => JoinLinkProperties.Contains(property.Name) || IsMeetingAddress(link)));
        }
        kept.ExceptWith(others);

        EmailBody body = request.Body;
        string? text = GetPlainText(body);
        var calendarBody = new EmailBody();
        bool isMailText = TryUseCalendarDescription(request, item, calendarBody);
        string[] described = (isMailText ? FindLinks(calendarBody.Text, calendarBody.Html) : FindLinks(text, body.Html)).ToArray();
        string? declared = GetOnlineMeetingLink(request);
        string? join = declared ?? (joinLinks.Any(IsWebAddress) ? null : FindLinks(request.Appointment?.Location, null).Concat(described)
            .Concat(isMailText ? FindLinks(text, body.Html) : Array.Empty<string>()).FirstOrDefault(IsMeetingAddress));
        if (join != null) {
            links.Add(join);
            joinLinks.Add(join);
        }

        bool isReplaced = newText != null && !joinLinks.Any(link => CalendarComparison.IsLinkIn(newText, link)) &&
            FindLinks(newText, null).Any(link => IsMeetingAddress(link) || joinLinks.Any(old => !IsMeetingAddress(old) && HasSameHost(old, link)));
        foreach (string link in links) {
            if (!isReplaced || !joinLinks.Contains(link)) AddLink(draft, link);
        }
        if (!isReplaced) draft.OnlineMeetingLink = declared;

        var omitted = (request.MimeSemanticProjectionLosses ?? new List<string>()).Where(name => !kept.Contains(name.Split(';')[0])).ToList();
        if (newText != null) {
            string held = GetReadableText(draft);
            omitted.AddRange(links.Concat(described).Distinct().Where(link => !CalendarComparison.IsLinkIn(held, link)));
        }
        return omitted;

        static bool HasSameHost(string left, string right) => Uri.TryCreate(left, UriKind.Absolute, out Uri? first) && Uri.TryCreate(right, UriKind.Absolute, out Uri? second) &&
            first.Host.Length > 0 && string.Equals(first.Host, second.Host, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>Gets the text of a body that can also have only one of the other forms.</summary>
    internal static string? GetPlainText(EmailBody body) => !string.IsNullOrWhiteSpace(body.Text) ? body.Text :
        body.Html != null ? GetPlainText(body.Html) :
        body.Rtf != null ? EmailStoreSearchText.RtfToText(body.Rtf, body.Rtf.Length, CancellationToken.None, preserveParagraphs: true) : body.Text;

    /// <summary>Gets the text of a description with markup, followed by the links that only its markup has.</summary>
    private static string GetPlainText(string html) {
        string text = EmailStoreSearchText.HtmlToText(html, int.MaxValue);
        return string.Join("\r\n", new[] { text }.Concat(FindLinks(null, html).Distinct().Where(link => !CalendarComparison.IsLinkIn(text, link)))).TrimStart();
    }

    private static void AddLink(EmailDocument draft, string link) {
        EmailBody body = draft.Body;
        string? location = draft.Appointment!.Location;
        if (!CalendarComparison.IsLinkIn(body.Text + "\n" + location, link)) {
            body.Text = string.IsNullOrWhiteSpace(body.Text) ? link : body.Text!.TrimEnd() + "\r\n\r\n" + link;
            // Outlook would show the rich text, which does not have the link.
            body.Rtf = null;
        }
        if (body.Html is not { } html || CalendarComparison.IsLinkIn(WebUtility.HtmlDecode(html) + "\n" + location, link)) return;
        string encoded = WebUtility.HtmlEncode(link);
        // A calendar can have any text here. Only an address can be followed.
        if (AnyLink.Match(link) is { Success: true } match && match.Length == link.Length) encoded = string.Concat("<a href=\"", encoded, "\">", encoded, "</a>");
        int end = html.LastIndexOf("</body", StringComparison.OrdinalIgnoreCase);
        body.Html = html.Insert(end < 0 ? html.Length : end, string.Concat("<p>", encoded, "</p>"));
    }
}
