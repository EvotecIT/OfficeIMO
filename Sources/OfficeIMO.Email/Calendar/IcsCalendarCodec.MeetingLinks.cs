using System.Net;
using System.Text.RegularExpressions;
using OfficeIMO.Email.Store;

namespace OfficeIMO.Email;

/// <summary>Finds the link to join an online meeting and keeps it when the meeting changes.</summary>
internal static partial class IcsCalendarCodec {
    private const string TeamsLinkProperty = "X-MICROSOFT-SKYPETEAMSMEETINGURL";
    internal const string OnlineMeetingLinkProperty = "X-MICROSOFT-ONLINEMEETINGEXTERNALLINK";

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

    private const int MaxComparedLinks = 1000;

    private static readonly char[] LocationSeparators = { ' ', '\t', '\r', '\n', ';', ',', '|', '/', ':', '-', '\u2013', '\u2014' };

    private static bool IsMeetingAddress(string link) => TeamsAddress.IsMatch(link) || OtherMeetingAddress.IsMatch(link);

    /// <summary>
    /// Gets the link to join behind one that a mail gateway rewrote, and any other link as it is. The rewritten one names the
    /// person who got the message and is another one for everybody else, so it is never the link of the meeting.
    /// </summary>
    private static string UnwrapMeetingLink(string link) => EmailLinkWrappers.MayBeIn(link) && EmailLinkWrappers.FindDestination(link) is { } destination &&
        IsWebAddress(destination) && IsMeetingAddress(destination) ? destination : link;

    /// <summary>Gets a text to compare links with. It has the links to join that a mail gateway rewrote the way the meeting has them.</summary>
    private static string UnwrapMeetingLinks(string text) => !EmailLinkWrappers.MayBeIn(text) ? text : AnyLink.Replace(text, match => {
        string link = TrimSentence(match.Value);
        return UnwrapMeetingLink(link) + match.Value.Substring(link.Length);
    });

    /// <summary>Gets the link to join that the calendar or Outlook's properties of an item declare.</summary>
    internal static string? GetOnlineMeetingLink(EmailDocument document) {
        if (ReadEditedMeeting(document).Link is { } edited) return edited;
        if (document.OnlineMeetingLink is { } own) return FindReplacement(document, own) ?? own;
        string? link = GetStoredLink(document);
        // An item says itself which link counts, until its text is changed.
        return link != null && document.Mapi.GetValueOrDefault(MapiKnownProperties.PidTag.Body) is { } stored && stored != document.Body.Text ? FindReplacement(document, link) ?? link : link;
    }

    private static string? GetStoredLink(EmailDocument document) => ReadLink(document, TeamsLink) ?? ReadLink(document, OnlineMeetingLink) ??
        (document.Mapi.GetNullableValue(ConferencingType) is 1 or 2 ? ReadLink(document, NetShowLink) : null);

    private static string? ReadLink(EmailDocument document, MapiPropertyKey<string> key) =>
        document.Mapi.GetValueOrDefault(key)?.Trim() is { } value && IsWebAddress(value) ? UnwrapMeetingLink(value) : null;

    /// <summary>The text of a draft can be changed to another meeting. The one people read counts then.</summary>
    private static string? FindReplacement(EmailDocument document, string link) => CalendarComparison.IsLinkIn(GetReadableText(document), link) ? null :
        FindLinks(document.Body.Text, document.Body.Html).Concat(FindLinks(document.Appointment?.Location, null)).FirstOrDefault(other => CanReplace(other, link));

    /// <summary>
    /// Tells whether a link can be the one to join instead of another. For a service that is not known, it has to look like the old
    /// one: the same server and depth, and no file.
    /// </summary>
    private static bool CanReplace(string link, string old) {
        if (IsMeetingAddress(link)) return true;
        if (!IsWebAddress(link) || IsMeetingAddress(old) || !Uri.TryCreate(old, UriKind.Absolute, out Uri? first) || !Uri.TryCreate(link, UriKind.Absolute, out Uri? second) ||
            first.Host.Length == 0 || !string.Equals(first.Host, second.Host, StringComparison.OrdinalIgnoreCase)) return false;
        string[] oldPath = first.AbsolutePath.Trim('/').Split('/'), path = second.AbsolutePath.Trim('/').Split('/');
        return path.Length == oldPath.Length && path[path.Length - 1].Length > 0 == oldPath[oldPath.Length - 1].Length > 0 &&
            (path[path.Length - 1].IndexOf('.') < 0 || oldPath[oldPath.Length - 1].IndexOf('.') >= 0) && path.Take(path.Length - 1).SequenceEqual(oldPath.Take(oldPath.Length - 1));
    }

    /// <summary>Tells whether a property has the link that the calendar of the item is written with.</summary>
    internal static bool IsOnlineMeetingLink(EmailDocument document, MapiNamedProperty name, object? value) =>
        (TeamsLink.Name!.Equals(name) || OnlineMeetingLink.Name!.Equals(name) || NetShowLink.Name!.Equals(name)) &&
        value is string link && UnwrapMeetingLink(link.Trim()) == GetOnlineMeetingLink(document);

    private static bool IsWebAddress(string value) => AnyLink.Match(value) is { Success: true } match && match.Length == value.Length &&
        (value.StartsWith("https://", StringComparison.OrdinalIgnoreCase) || value.StartsWith("http://", StringComparison.OrdinalIgnoreCase));

    private static string? FindOnlineMeetingLink(IReadOnlyList<IcsProperty> properties) {
        try {
            return JoinLinkProperties.SelectMany(name => properties.Where(property => property.Name == name)).SelectMany(CalendarComparison.FindLinks).FirstOrDefault(IsWebAddress) is { } link
                ? UnwrapMeetingLink(link) : null;
        } catch (RegexMatchTimeoutException) {
            // An item can be read without it.
            return null;
        }
    }

    private static void WriteOnlineMeetingLink(EmailContentLineOutput output, EmailDocument document) {
        if (GetOnlineMeetingLink(document) is { } link) AppendText(output, TeamsAddress.IsMatch(link) ? TeamsLinkProperty : OnlineMeetingLinkProperty, link);
    }

    /// <summary>Stores the link of an item that was not read from Outlook's format where Outlook has it, or the one of a changed text instead of the old one.</summary>
    internal static void SetOnlineMeetingLink(MsgPropertyBuilder properties, EmailDocument document) {
        if (GetOnlineMeetingLink(document) is not { } link) return;
        string? stored = GetStoredLink(document);
        if (document.OnlineMeetingLink == null && link == stored) return;
        if (stored != null && link != stored) {
            foreach (MapiPropertyKey<string> key in new[] { TeamsLink, OnlineMeetingLink, NetShowLink }) {
                if (ReadLink(document, key) != null) properties.Remove(key);
            }
        }
        properties.Set(TeamsAddress.IsMatch(link) ? TeamsLink : OnlineMeetingLink, link);
    }

    private static string GetReadableText(EmailDocument document) =>
        UnwrapMeetingLinks(string.Concat(GetBodyText(document.Body), "\n", document.Appointment?.Location));

    private static string GetBodyText(EmailBody body) => UnwrapMeetingLinks(string.Concat(body.Text, "\n", body.Html == null ? null : WebUtility.HtmlDecode(body.Html)));

    private static IEnumerable<string> FindLinks(string? text, string? html) {
        IEnumerable<string> links = AnyLink.Matches(text ?? string.Empty).Cast<Match>().Select(match => UnwrapMeetingLink(TrimSentence(match.Value)));
        return html == null ? links : links.Concat(Anchor.Matches(html).Cast<Match>()
            .Select(match => WebUtility.HtmlDecode(match.Groups[1].Value + match.Groups[2].Value + match.Groups[3].Value).Trim())
            .Where(link => AnyLink.IsMatch(link) && !MailMergeUrl.HasUnsafeScheme(link, allowImageData: false)).Select(UnwrapMeetingLink));
    }

    /// <summary>Takes off what follows a link in a sentence, which matches too.</summary>
    private static string TrimSentence(string link) {
        bool closesRound = link.IndexOf('(') < 0, closesSquare = link.IndexOf('[') < 0;
        int length = link.Length;
        while (link[length - 1] is '.' or ',' or ':' or ';' or '!' or '?' || closesRound && link[length - 1] == ')' || closesSquare && link[length - 1] == ']') length--;
        return link.Substring(0, length);
    }

    /// <summary>
    /// Adds the links of the meeting that the draft of an update does not have: those the calendar has outside of its description,
    /// because an appointment has no other place for them, and the one to join when a new text replaced it. A new text that has
    /// another link to join replaces the old one.
    /// </summary>
    /// <returns>What the update leaves out: names of calendar properties, and links that went with the old description.</returns>
    internal static IReadOnlyList<string> KeepMeetingLinks(EmailDocument request, CalendarItem? item, string? newText, EmailDocument draft, bool losesOccurrenceText) {
        var links = new List<string>();
        var joinLinks = new HashSet<string>(StringComparer.Ordinal);
        var kept = new HashSet<string>(StringComparer.Ordinal);
        var others = new HashSet<string>(StringComparer.Ordinal);
        foreach (IcsProperty property in item?.Properties ?? Array.Empty<IcsProperty>()) {
            string[] found = CalendarComparison.FindLinks(property).Where(link => !MailMergeUrl.HasUnsafeScheme(link, allowImageData: false)).Select(UnwrapMeetingLink).ToArray();
            (found.Length > 0 ? kept : others).Add(property.Name);
            links.AddRange(found);
            joinLinks.UnionWith(found.Where(link => JoinLinkProperties.Contains(property.Name) || IsMeetingAddress(link)));
        }
        kept.ExceptWith(others);

        EmailBody body = request.Body;
        string? text = GetPlainText(body);
        var calendarBody = new EmailBody();
        bool isMailText = TryUseCalendarDescription(request, item, calendarBody);
        string[] described = (isMailText ? FindLinks(calendarBody.Text, calendarBody.Html) : FindLinks(text, body.Html)).ToArray();
        string? declared = GetOnlineMeetingLink(request);
        string? join = declared ?? (joinLinks.Any(IsWebAddress) ? null : FindLinks(GetMeetingLocation(request), null).Concat(described)
            .Concat(isMailText ? FindLinks(text, body.Html) : Array.Empty<string>()).FirstOrDefault(IsMeetingAddress));
        if (join != null) {
            links.Add(join);
            joinLinks.Add(join);
        }

        string? comparedText = newText == null ? null : UnwrapMeetingLinks(newText);
        string? replacement = comparedText == null || joinLinks.Any(link => CalendarComparison.IsLinkIn(comparedText, link)) ? null
            : FindLinks(newText, null).FirstOrDefault(link => IsMeetingAddress(link) || joinLinks.Any(old => CanReplace(link, old)));
        if (replacement != null) {
            HashSet<string> places = FindReplacedLinks(draft.Appointment!.Location, comparedText!, joinLinks.Contains);
            if (places.Count > 0) draft.Appointment.Location = RemoveLinks(draft.Appointment.Location!, places);
            links.AddRange(places);
            joinLinks.UnionWith(places);
        }
        AddLinks(draft, links.Where(link => replacement == null || !joinLinks.Contains(link)));
        draft.OnlineMeetingLink = replacement ?? declared;
        if (draft.Appointment!.Location is { } place) draft.ComposedMeeting = new ComposedMeeting(draft.Body.Text, draft.Body.Html, place);

        var omitted = (request.MimeSemanticProjectionLosses ?? new List<string>()).Where(name => !kept.Contains(name.Split(';')[0]) &&
            (name != DescriptionOfOccurrence || !losesOccurrenceText && !KeepsOccurrenceDescriptions(item, draft))).ToList();
        if (losesOccurrenceText) omitted.Add(DescriptionOfOccurrence);
        if (newText != null) {
            string held = GetReadableText(draft);
            omitted.AddRange(FindMissingLinks(held, links.Concat(described)));
        }
        return omitted;
    }

    /// <summary>Takes links out of a line, each together with the brackets around it and one of the signs that separate it from the rest.</summary>
    private static string? RemoveLinks(string text, HashSet<string> links) {
        // From the last to the first. What stays moves to the end of the array, which has room for it because the links are longer.
        char[] line = text.ToCharArray();
        int end = line.Length, rest = line.Length;
        foreach (Match match in AnyLink.Matches(text).Cast<Match>().Reverse()) {
            string link = TrimSentence(match.Value);
            if (!links.Contains(UnwrapMeetingLink(link))) continue;
            int first = match.Index, next = first + link.Length;
            rest -= end - next;
            Array.Copy(line, next, line, rest, end - next);
            while (first > 0 && rest < line.Length && line[first - 1] is '(' or '[' or '<' && line[rest] is ')' or ']' or '>') {
                first--;
                rest++;
            }
            int left = first, right = rest;
            while (left > 0 && IsSeparator(line[left - 1])) left--;
            while (right < line.Length && IsSeparator(line[right])) right++;
            end = left;
            if (left == 0 || right == line.Length || line[left - 1] is '(' or '[' || line[right] is ')' or ']') {
                rest = right;
                continue;
            }
            string before = new string(line, left, first - left);
            // "Online: link; Room 1" keeps the semicolon.
            if (before.Length == 0 || (string.IsNullOrWhiteSpace(before) || before.IndexOf(':') >= 0) && !string.IsNullOrWhiteSpace(new string(line, rest, right - rest))) continue;
            before = before.TrimEnd() + " ";
            rest = right - before.Length;
            before.CopyTo(0, line, rest, before.Length);
        }
        string result = new string(line, 0, end) + new string(line, rest, line.Length - rest);
        return string.IsNullOrWhiteSpace(result) ? null : result;

        static bool IsSeparator(char value) => Array.IndexOf(LocationSeparators, value) >= 0;
    }

    /// <summary>
    /// Finds the links that a text does not have, each once. Looking for very many links in a long text would take too long, so
    /// after the first ones only a link that is written in the same way counts. Another one is then in the result without need.
    /// </summary>
    private static List<string> FindMissingLinks(string text, IEnumerable<string> links) {
        var known = new HashSet<string>(FindLinks(text, null), StringComparer.Ordinal);
        var missing = new List<string>();
        int remaining = MaxComparedLinks;
        foreach (string link in links) {
            if (!known.Add(link) || remaining-- > 0 && (CalendarComparison.IsLinkIn(text, link) || missing.Any(other => CalendarComparison.IsLinkIn(other, link)))) continue;
            missing.Add(link);
        }
        return missing;
    }

    /// <summary>Gets the text of a body that can also have only one of the other forms.</summary>
    internal static string? GetPlainText(EmailBody body) => !string.IsNullOrWhiteSpace(body.Text) ? body.Text :
        body.Html != null ? GetPlainText(body.Html) :
        body.Rtf != null ? EmailStoreSearchText.RtfToText(body.Rtf, body.Rtf.Length, CancellationToken.None, preserveParagraphs: true) : body.Text;

    /// <summary>Gets the text of a description with markup, followed by the links that only its markup has.</summary>
    private static string GetPlainText(string html) {
        string text = EmailStoreSearchText.HtmlToText(html, int.MaxValue);
        return string.Join("\r\n", new[] { text }.Concat(FindMissingLinks(UnwrapMeetingLinks(text), FindLinks(null, html)))).TrimStart();
    }

    private static void AddLinks(EmailDocument draft, IEnumerable<string> added) {
        EmailBody body = draft.Body;
        string? location = draft.Appointment!.Location;
        string[] links = added.ToArray();
        List<string> missing = FindMissingLinks(UnwrapMeetingLinks(body.Text + "\n" + location), links);
        if (missing.Count > 0) {
            string list = string.Join("\r\n\r\n", missing);
            body.Text = string.IsNullOrWhiteSpace(body.Text) ? list : body.Text!.TrimEnd() + "\r\n\r\n" + list;
            // Outlook would show the rich text, which does not have the links.
            body.Rtf = null;
        }
        if (body.Html is not { } html || (missing = FindMissingLinks(UnwrapMeetingLinks(WebUtility.HtmlDecode(html) + "\n" + location), links)).Count == 0) return;
        int end = html.LastIndexOf("</body", StringComparison.OrdinalIgnoreCase);
        body.Html = html.Insert(end < 0 ? html.Length : end, string.Concat(missing.Select(ToParagraph)));

        static string ToParagraph(string link) {
            string encoded = WebUtility.HtmlEncode(link);
            // A calendar can have any text here. Only an address can be followed.
            if (AnyLink.Match(link) is { Success: true } match && match.Length == link.Length) encoded = string.Concat("<a href=\"", encoded, "\">", encoded, "</a>");
            return string.Concat("<p>", encoded, "</p>");
        }
    }
}
