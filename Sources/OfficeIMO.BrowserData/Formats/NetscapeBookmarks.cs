using System.Net;
using System.Text.RegularExpressions;

namespace OfficeIMO.BrowserData;

/// <summary>Reads the HTML every browser exports. It is a loose list of tags rather than well-formed HTML.</summary>
internal sealed class NetscapeBookmarkReader {
    internal const string RoleAttribute = "OFFICEIMO_ROLE", MobileRole = "mobile", ReadingListId = "com.apple.ReadingList";

    private static readonly HashSet<string> Modelled = new(StringComparer.OrdinalIgnoreCase) {
        "HREF", "ADD_DATE", "LAST_MODIFIED", "TAGS", "SHORTCUTURL", "PERSONAL_TOOLBAR_FOLDER", "UNFILED_BOOKMARKS_FOLDER", RoleAttribute, "ID"
    };

    private readonly string _html;
    private readonly BookmarkBuilder _building;
    private readonly Stack<BrowserBookmarkFolder> _open = new();
    // Items outside every known top folder. Chromium browsers put Other bookmarks there, Firefox its menu.
    private readonly BrowserBookmarkFolder _loose = new(0);
    private BrowserBookmarkFolder? _pending;
    private BrowserBookmark? _last;
    private bool _isFirefox, _isInHeader = true;
    private int _unclosedComment = int.MaxValue;

    private NetscapeBookmarkReader(string html, BookmarkBuilder building) => (_html, _building) = (html, building);

    internal static void Read(byte[] bytes, Encoding? encoding, BookmarkBuilder building) =>
        new NetscapeBookmarkReader(encoding?.GetString(bytes).TrimStart('\uFEFF') ?? Decode(bytes, building), building).Read();

    private static string Decode(byte[] bytes, BookmarkBuilder building) {
        try {
            string text = BookmarkReader.Json(bytes);
            // Other encodings hardly ever make valid UTF-8 by chance, while tools that convert a file often leave the old name in it.
            if (!BookmarkReader.StartsWith(bytes, Encoding.UTF8.GetPreamble()) && text.Any(static character => character > 127) && DeclaredCodePage(bytes) is { } other) {
                building.Bookmarks.LoadDiagnostics.Add(BookmarkFindings.Diagnostic(
                    $"The file names {other.WebName} as its encoding, but was read as UTF-8, which its content fits. If titles look wrong, set {nameof(BrowserBookmarksLoadOptions)}.{nameof(BrowserBookmarksLoadOptions.Encoding)}.",
                    OfficeConversionLossKind.None));
            }
            return text;
        } catch (DecoderFallbackException) {
            // Old exports use the system's code page, and some name it.
            return (DeclaredCodePage(bytes) ?? OfficeCodePages.GetEncoding(1252)).GetString(bytes);
        }
    }

    /// <summary>The encoding the file names, unless that is unknown or can't be right: UTF-8, plain ASCII, or one in which the name itself would be unreadable.</summary>
    private static Encoding? DeclaredCodePage(byte[] bytes) {
        Match charset = Regex.Match(Encoding.ASCII.GetString(bytes, 0, Math.Min(bytes.Length, 4096)), @"<meta\b[^>]*\bcharset\s*=\s*[""']?([\w-]+)", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        if (!charset.Success) return null;
        try {
            Encoding encoding = OfficeCodePages.GetEncoding(charset.Groups[1].Value);
            return encoding.CodePage is 65001 or 20127 or 1200 or 1201 or 12000 or 12001 ? null : encoding;
        } catch (Exception exception) when (exception is ArgumentException or NotSupportedException) {
            return null;
        }
    }

    private void Read() {
        for (int position = _html.IndexOf('<'); position >= 0; position = position < _html.Length ? _html.IndexOf('<', position) : -1) {
            _building.CancellationToken.ThrowIfCancellationRequested();
            if (string.CompareOrdinal(_html, position, "<!--", 0, 4) == 0) {
                int end = CommentEnd(position);
                position = end < 0 ? _html.Length : end;
                continue;
            }
            bool closing = position + 1 < _html.Length && _html[position + 1] == '/';
            int nameStart = position + (closing ? 2 : 1), nameEnd = nameStart;
            while (nameEnd < _html.Length && char.IsLetterOrDigit(_html[nameEnd])) nameEnd++;
            string name = _html.Substring(nameStart, nameEnd - nameStart).ToUpperInvariant();
            position = nameEnd == nameStart ? position + 1 : ReadTag(name, closing, nameEnd);
        }
        BrowserBookmarkFolder target = _isFirefox ? _building.Bookmarks.Menu : _building.Bookmarks.Other;
        BrowserBookmarkNode[] loose = _loose.Children.ToArray();
        _loose.Clear();
        foreach (BrowserBookmarkNode node in loose) target.Add(node);
    }

    private BrowserBookmarkFolder Current => _open.Count > 0 ? _open.Peek() : _loose;

    // The list around a root folder isn't a level of its own.
    private int ItemDepth {
        get {
            int depth = 0;
            for (BrowserBookmarkFolder? folder = Current; folder != null; folder = folder.Parent) depth++;
            return depth;
        }
    }

    /// <summary>Handles one tag whose name ends at <paramref name="position"/>, and returns where to go on.</summary>
    private int ReadTag(string name, bool closing, int position) {
        if (closing) {
            if (name == "DL") {
                if (_open.Count > 0) _open.Pop();
                _pending = null;
                _last = null;
            }
            return position;
        }
        // Firefox is known by the tags above its list or by the attribute of a top folder, never by what a bookmark says.
        if (_isInHeader && name == "META") {
            var attributes = new List<KeyValuePair<string, string>>();
            position = AfterTag(position, attributes);
            _isFirefox |= "Content-Security-Policy".Equals(Find(attributes, "HTTP-EQUIV"), StringComparison.OrdinalIgnoreCase);
            return position;
        }
        if (_isInHeader && name == "H1") {
            position = Text(AfterTag(position, null), "</H1", out string heading);
            _isFirefox |= heading.Trim() == BrowserBookmarks.MenuName;
            return position;
        }
        _isInHeader &= name is not ("DL" or "DT" or "H3" or "A" or "HR" or "DD");
        switch (name) {
            case "DL":
                _open.Push(_pending ?? Current);
                if (_open.Count > _building.MaxDepth + 3) _building.Count(_open.Count - 2);
                _pending = null;
                return position;
            case "HR":
                _building.Count();
                Current.AddSeparator();
                return AfterTag(position, null);
            case "H3": {
                var attributes = new List<KeyValuePair<string, string>>();
                position = Text(AfterTag(position, attributes), "</H3", out string title);
                BrowserBookmarkFolder? folder = RootFor(title, attributes);
                if (folder == null) {
                    _building.Count(ItemDepth);
                    folder = Current.AddFolder(title);
                }
                ReadFields(folder, attributes);
                (_pending, _last) = (folder, null);
                return position;
            }
            case "A": {
                var attributes = new List<KeyValuePair<string, string>>();
                position = Text(AfterTag(position, attributes), "</A", out string title);
                _building.Count(ItemDepth);
                if (Find(attributes, "HREF") is not { } url) {
                    _building.Findings.Add("Bookmarks without an address aren't read", OfficeConversionLossKind.Omission, Current);
                    return position;
                }
                _last = Current.AddBookmark(title, url);
                ReadFields(_last, attributes);
                foreach (string tag in (Find(attributes, "TAGS") ?? string.Empty).Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries))
                    _last.Tags.Add(BookmarkText.Valid(tag.Trim()));
                _last.Keyword = Find(attributes, "SHORTCUTURL");
                return position;
            }
            case "DD":
                position = Text(AfterTag(position, null), "<", out string description);
                if (description.Trim().Length == 0) return position;
                if (_last != null) _last.Description = BookmarkText.Valid(description.Trim());
                else _building.Findings.Add("Folder descriptions aren't read", OfficeConversionLossKind.Omission, _pending);
                return position;
            default:
                return position;
        }
    }

    private BrowserBookmarkFolder? RootFor(string title, List<KeyValuePair<string, string>> attributes) {
        BrowserBookmarks bookmarks = _building.Bookmarks;
        if (Find(attributes, "ID") == ReadingListId) return Root(bookmarks.ReadingList, title);
        if (_open.Count > 1) return null;
        if (IsTrue("PERSONAL_TOOLBAR_FOLDER")) return Root(bookmarks.Toolbar, title);
        if (IsTrue("UNFILED_BOOKMARKS_FOLDER")) {
            _isFirefox = true;
            return Root(bookmarks.Other, title);
        }
        if (Find(attributes, RoleAttribute) == MobileRole) return Root(bookmarks.Mobile, title);
        // Safari marks its folders only with their names.
        if (Find(attributes, "FOLDED") == null) return null;
        return title is "Favorites" or "BookmarksBar" ? Root(bookmarks.Toolbar, title) : title is "Bookmarks Menu" or "BookmarksMenu" ? Root(bookmarks.Menu, title) : null;

        bool IsTrue(string name) => string.Equals(Find(attributes, name), "true", StringComparison.OrdinalIgnoreCase);
    }

    // A second folder claiming the same role stays an ordinary folder.
    private static BrowserBookmarkFolder? Root(BrowserBookmarkFolder root, string title) {
        if (root.Children.Count > 0) return null;
        if (title.Length > 0) root.Title = title;
        return root;
    }

    private void ReadFields(BrowserBookmarkNode node, List<KeyValuePair<string, string>> attributes) {
        node.Added = Date(attributes, "ADD_DATE", node);
        node.Modified = Date(attributes, "LAST_MODIFIED", node);
        // Written back as is, so nothing that could run in a page that shows the file.
        KeyValuePair<string, string>[] unknown = attributes.Where(attribute => !Modelled.Contains(attribute.Key)).ToArray();
        KeyValuePair<string, string>[] safe = unknown.Where(static attribute =>
            !attribute.Key.StartsWith("ON", StringComparison.OrdinalIgnoreCase) && !attribute.Key.Equals("STYLE", StringComparison.OrdinalIgnoreCase)).ToArray();
        _building.Findings.Add("Event and style attributes aren't kept", OfficeConversionLossKind.Omission, node, unknown.Length - safe.Length);
        node.Native = NativeFields.From(NativeFormat.Html, safe.Select(static attribute => JsonBookmarkFields.Field(attribute.Key, BookmarkText.Valid(attribute.Value))));
    }

    private DateTimeOffset? Date(List<KeyValuePair<string, string>> attributes, string name, BrowserBookmarkNode node) {
        if (Find(attributes, name) is not { Length: > 0 } text) return null;
        long? value = long.TryParse(text, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out long parsed) ? parsed : null;
        // Seconds by the format; some tools write milliseconds or microseconds, which as seconds would be millennia away.
        long scale = value > 100_000_000_000_000 ? 1 : value > 100_000_000_000 ? 1_000 : 1_000_000;
        DateTimeOffset? date = value is { } number ? BookmarkText.FromUnixMicroseconds(number * scale) : null;
        if (date == null && value != 0) _building.Findings.Add("Dates that can't be read are left empty", OfficeConversionLossKind.Omission, node);
        return date;
    }

    private static string? Find(List<KeyValuePair<string, string>> attributes, string name) {
        foreach (KeyValuePair<string, string> attribute in attributes)
            if (attribute.Key.Equals(name, StringComparison.OrdinalIgnoreCase)) return attribute.Value;
        return null;
    }

    /// <summary>
    /// Reads text up to <paramref name="end"/>, without the tags and comments inside it. Where the end is missing, the text stops at the next item, so the list goes on.
    /// </summary>
    private int Text(int position, string end, out string text) {
        var plain = new StringBuilder();
        bool isTag = false;
        for (; position < _html.Length; position++) {
            char character = _html[position];
            if (character == '<') {
                if (!isTag && CommentEnd(position) is >= 0 and int after) {
                    position = after - 1;
                    continue;
                }
                int start = position;
                if (StartsWith(start, end) || ItemTags.Any(tag => StartsWith(start, tag))) break;
                isTag = true;
            } else if (character == '>' && isTag) isTag = false;
            else if (!isTag) plain.Append(character);
        }
        text = WebUtility.HtmlDecode(plain.ToString());
        return position;
    }

    /// <summary>The place after the comment that starts here, or -1 when none does or it has no end.</summary>
    private int CommentEnd(int position) {
        if (position >= _unclosedComment || !StartsWith(position, "<!--")) return -1;
        int end = _html.IndexOf("-->", position + 2, StringComparison.Ordinal);
        if (end >= 0) return end + 3;
        // No later one has an end either, and looking for it every time would take long.
        _unclosedComment = position;
        return -1;
    }

    private static readonly string[] ItemTags = { "<DT", "<DL", "</DL", "<DD", "<HR" };

    private bool StartsWith(int position, string tag) => string.Compare(_html, position, tag, 0, tag.Length, StringComparison.OrdinalIgnoreCase) == 0;

    /// <summary>Reads the attributes up to the end of the tag. A null list skips them.</summary>
    private int AfterTag(int position, List<KeyValuePair<string, string>>? attributes) {
        while (position < _html.Length) {
            char character = _html[position];
            if (character == '>') return position + 1;
            if (!IsNameCharacter(character)) {
                position++;
                continue;
            }
            int nameStart = position;
            while (position < _html.Length && IsNameCharacter(_html[position])) position++;
            string name = _html.Substring(nameStart, position - nameStart);
            string value = string.Empty;
            int next = Space(position);
            if (next < _html.Length && _html[next] == '=') {
                position = Space(next + 1);
                if (position < _html.Length && _html[position] is '"' or '\'') {
                    int close = _html.IndexOf(_html[position], position + 1);
                    if (close < 0) close = _html.Length;
                    value = _html.Substring(position + 1, close - position - 1);
                    position = Math.Min(close + 1, _html.Length);
                } else {
                    int start = position;
                    while (position < _html.Length && _html[position] != '>' && !char.IsWhiteSpace(_html[position])) position++;
                    value = _html.Substring(start, position - start);
                }
            }
            attributes?.Add(new KeyValuePair<string, string>(name, WebUtility.HtmlDecode(value)));
        }
        return position;
    }

    private int Space(int position) {
        while (position < _html.Length && char.IsWhiteSpace(_html[position])) position++;
        return position;
    }

    private static bool IsNameCharacter(char character) => character < 128 && char.IsLetterOrDigit(character) || character is '_' or '-' or ':';
}

internal sealed class NetscapeBookmarkWriter {
    private readonly StringBuilder _html = new();
    private readonly BookmarkFindings _findings;
    private readonly CancellationToken _cancellationToken;

    private NetscapeBookmarkWriter(BookmarkFindings findings, CancellationToken cancellationToken) =>
        (_findings, _cancellationToken) = (findings, cancellationToken);

    internal static byte[] Write(BrowserBookmarks bookmarks, BookmarkFindings findings, CancellationToken cancellationToken) =>
        new UTF8Encoding(false).GetBytes(new NetscapeBookmarkWriter(findings, cancellationToken).Write(bookmarks));

    /// <summary>The top folder whose content stands in the file without a folder around it.</summary>
    internal static BrowserBookmarkFolder Unmarked(BrowserBookmarks bookmarks) => bookmarks.Menu.Children.Count > 0 ? bookmarks.Menu : bookmarks.Other;

    private string Write(BrowserBookmarks bookmarks) {
        // Browsers put what is outside a marked folder in their default place: Chromium in Other bookmarks, Firefox in its menu.
        bool hasMenu = Unmarked(bookmarks) == bookmarks.Menu;
        _html.Append("<!DOCTYPE NETSCAPE-Bookmark-file-1>\n<META HTTP-EQUIV=\"Content-Type\" CONTENT=\"text/html; charset=UTF-8\">\n<TITLE>Bookmarks</TITLE>\n<H1>")
            .Append(hasMenu ? BrowserBookmarks.MenuName : "Bookmarks").Append("</H1>\n<DL><p>\n");
        if (bookmarks.Toolbar.Children.Count > 0) Folder(bookmarks.Toolbar, 1, " PERSONAL_TOOLBAR_FOLDER=\"true\"");
        Children(hasMenu ? bookmarks.Menu : bookmarks.Other, 1);
        if (hasMenu && bookmarks.Other.Children.Count > 0) Folder(bookmarks.Other, 1, " UNFILED_BOOKMARKS_FOLDER=\"true\"");
        if (bookmarks.Mobile.Children.Count > 0) {
            _findings.Add("Bookmark HTML has no place for mobile bookmarks, so browsers import them as a folder", OfficeConversionLossKind.Approximation, bookmarks.Mobile);
            Folder(bookmarks.Mobile, 1, $" {NetscapeBookmarkReader.RoleAttribute}=\"{NetscapeBookmarkReader.MobileRole}\"");
        }
        if (bookmarks.ReadingList.Children.Count > 0) Folder(bookmarks.ReadingList, 1, $" id=\"{NetscapeBookmarkReader.ReadingListId}\"");
        return _html.Append("</DL><p>\n").ToString();
    }

    private void Children(BrowserBookmarkFolder folder, int depth) {
        foreach (BrowserBookmarkNode node in folder.Children) {
            _cancellationToken.ThrowIfCancellationRequested();
            switch (node) {
                case BrowserBookmarkFolder nested:
                    Folder(nested, depth, string.Empty);
                    break;
                case BrowserBookmark bookmark:
                    Bookmark(bookmark, depth);
                    break;
                default:
                    Indent(depth).Append("<HR>\n");
                    break;
            }
        }
    }

    private void Folder(BrowserBookmarkFolder folder, int depth, string role) {
        Indent(depth).Append("<DT><H3");
        Fields(folder);
        _html.Append(role).Append('>');
        Text(folder.Title, folder);
        _html.Append("</H3>\n");
        Indent(depth).Append("<DL><p>\n");
        Children(folder, depth + 1);
        Indent(depth).Append("</DL><p>\n");
    }

    private void Bookmark(BrowserBookmark bookmark, int depth) {
        Indent(depth).Append("<DT><A");
        Attribute("HREF", bookmark.Url, bookmark);
        Fields(bookmark);
        if (!string.IsNullOrEmpty(bookmark.Keyword)) Attribute("SHORTCUTURL", bookmark.Keyword!, bookmark);
        if (bookmark.Tags.Count > 0) {
            if (bookmark.Tags.Any(static tag => tag.IndexOf(',') >= 0))
                _findings.Add("Bookmark HTML separates tags with commas, so a tag with a comma becomes several", OfficeConversionLossKind.Approximation, bookmark);
            Attribute("TAGS", string.Join(",", bookmark.Tags), bookmark);
        }
        _html.Append('>');
        Text(bookmark.Title, bookmark);
        _html.Append("</A>\n");
        if (string.IsNullOrEmpty(bookmark.Description)) return;
        Indent(depth).Append("<DD>");
        Text(bookmark.Description!, bookmark);
        _html.Append('\n');
    }

    private void Fields(BrowserBookmarkNode node) {
        if (node.Added is { } added) Attribute("ADD_DATE", Seconds(added), node);
        if (node.Modified is { } modified) Attribute("LAST_MODIFIED", Seconds(modified), node);
        if (node.Native is { Format: NativeFormat.Html } native) {
            foreach (KeyValuePair<string, JsonData> value in native.Values) Attribute(value.Key, value.Value.GetString(), node);
        }
    }

    private static string Seconds(DateTimeOffset value) => Math.Max(0, BookmarkText.ToUnixSeconds(value)).ToString(CultureInfo.InvariantCulture);

    private StringBuilder Indent(int depth) => _html.Append(' ', depth * 4);

    private void Attribute(string name, string value, BrowserBookmarkNode node) {
        _html.Append(' ').Append(name).Append("=\"");
        Text(value, node);
        _html.Append('"');
    }

    private void Text(string text, BrowserBookmarkNode node) {
        string printable = BookmarkText.Printable(BookmarkText.Valid(text));
        if (printable.Length != text.Length) _findings.Add("Control characters are removed", OfficeConversionLossKind.Omission, node);
        foreach (char character in printable) {
            switch (character) {
                case '&': _html.Append("&amp;"); break;
                case '<': _html.Append("&lt;"); break;
                case '>': _html.Append("&gt;"); break;
                case '"': _html.Append("&quot;"); break;
                case '\'': _html.Append("&#39;"); break;
                case '\t' or '\n' or '\r': _html.Append("&#").Append((int)character).Append(';'); break;
                default: _html.Append(character); break;
            }
        }
    }
}
