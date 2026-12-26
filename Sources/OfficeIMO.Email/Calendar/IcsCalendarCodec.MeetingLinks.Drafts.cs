using System.Text.RegularExpressions;

namespace OfficeIMO.Email;

internal static partial class IcsCalendarCodec {
    /// <summary>What a meeting had when it was loaded or an update of it was made. It tells later which part was changed by hand.</summary>
    internal sealed class ComposedMeeting {
        internal ComposedMeeting(string? text, string? html, string location) {
            Text = text;
            Html = html;
            Location = location;
        }

        internal string? Text { get; }
        internal string? Html { get; }
        internal string Location { get; }
    }

    /// <summary>
    /// Remembers what a loaded meeting says, if its place has the link to join. The texts are the ones of the document, so this
    /// copies nothing.
    /// </summary>
    internal static void RememberMeeting(EmailDocument document) {
        if (!(document.Appointment?.Location is { } location) || location.IndexOf("://", StringComparison.Ordinal) <= 0) return;
        try {
            if (GetEarlierLink(document, location) is { } link && CalendarComparison.IsLinkIn(UnwrapMeetingLinks(location), link))
                document.ComposedMeeting = new ComposedMeeting(document.Body.Text, document.Body.Html, location);
        } catch (RegexMatchTimeoutException) {
            // An item can be read without it.
        }
    }

    /// <summary>Gets the link to join that a meeting declares, or else the one in its place.</summary>
    private static string? GetEarlierLink(EmailDocument document, string location) =>
        document.OnlineMeetingLink ?? GetStoredLink(document) ?? FindLinks(location, null).FirstOrDefault(IsMeetingAddress);

    /// <summary>The link to join and the place a changed meeting is saved with.</summary>
    private readonly struct EditedMeeting {
        internal EditedMeeting(string? location, string? link = null, string? unclearLink = null) {
            Location = location;
            Link = link;
            UnclearLink = unclearLink;
        }

        internal string? Location { get; }
        /// <summary>The link of a changed text that replaces the earlier one, or null.</summary>
        internal string? Link { get; }
        /// <summary>The earlier link when the place still has it and the text may name another meeting.</summary>
        internal string? UnclearLink { get; }
    }

    /// <summary>Gets the place of a meeting without the link to join that a changed text replaced.</summary>
    internal static string? GetMeetingLocation(EmailDocument document) => ReadEditedMeeting(document).Location;

    /// <summary>Gets the link to join in the place of a changed meeting whose text may name another meeting.</summary>
    internal static string? FindUnclearMeetingLink(EmailDocument document) => ReadEditedMeeting(document).UnclearLink;

    /// <summary>
    /// The place of a loaded meeting or an update can have the link to join of the earlier version. When the text is changed to
    /// another link, the place follows in the same way as when the text is passed to the update.
    /// </summary>
    private static EditedMeeting ReadEditedMeeting(EmailDocument document) {
        string? location = document.Appointment?.Location;
        if (document.ComposedMeeting is not { } composed || location == null || document.Body.Text == composed.Text && document.Body.Html == composed.Html) return new EditedMeeting(location);
        string? old = GetEarlierLink(document, composed.Location);
        if (old == null || !CalendarComparison.IsLinkIn(UnwrapMeetingLinks(location), old)) return new EditedMeeting(location);
        string text = GetBodyText(document.Body);
        if (CalendarComparison.IsLinkIn(text, old)) return new EditedMeeting(location);

        string[] candidates = FindLinks(document.Body.Text, document.Body.Html).Where(link => CanReplace(link, old)).ToArray();
        if (candidates.Length == 0) return new EditedMeeting(location);
        var known = new HashSet<string>(FindLinks(composed.Text, composed.Html), StringComparer.Ordinal);
        string? replacement = candidates.FirstOrDefault(link => !known.Contains(link));
        if (replacement == null) {
            // The text already had this one next to the old link, so only its author knows what taking the old one out means.
            bool isRemoved = CalendarComparison.IsLinkIn(UnwrapMeetingLinks(string.Concat(composed.Text, "\n", composed.Html == null ? null : System.Net.WebUtility.HtmlDecode(composed.Html))), old);
            return new EditedMeeting(location, unclearLink: isRemoved ? old : null);
        }
        // A place that was changed by hand and still has the old link stays as it is.
        return location == composed.Location ? new EditedMeeting(RemoveLinks(location, FindReplacedLinks(location, text, link => link == old)), replacement)
            : new EditedMeeting(location, replacement, old);
    }

    /// <summary>Finds the links to join in a place that a new text does not have. The place can have them next to the name of a room, which stays.</summary>
    private static HashSet<string> FindReplacedLinks(string? location, string text, Func<string, bool> isJoinLink) => new HashSet<string>(
        FindLinks(location, null).Where(link => (isJoinLink(link) || IsMeetingAddress(link)) && !CalendarComparison.IsLinkIn(text, link)), StringComparer.Ordinal);
}
