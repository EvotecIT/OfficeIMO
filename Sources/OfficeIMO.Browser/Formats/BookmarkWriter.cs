using OfficeIMO.Csv;
using OfficeIMO.Opml;

namespace OfficeIMO.Browser;

/// <summary>Writes bookmarks in every supported format.</summary>
internal static class BookmarkWriter {
    internal static readonly string[] Extensions = { ".html", ".htm", ".json", ".jsonlz4", ".csv", ".md", ".opml" };

    /// <summary>The formats an extension can mean, the preferred one first, or null when it means none.</summary>
    internal static IReadOnlyList<BrowserBookmarkFormat>? FormatsOf(string extension) => extension.ToLowerInvariant() switch {
        ".html" or ".htm" => new[] { BrowserBookmarkFormat.NetscapeHtml },
        ".json" => new[] { BrowserBookmarkFormat.FirefoxJson, BrowserBookmarkFormat.ChromiumJson },
        ".jsonlz4" => new[] { BrowserBookmarkFormat.FirefoxJsonLz4 },
        ".csv" => new[] { BrowserBookmarkFormat.Csv },
        ".md" => new[] { BrowserBookmarkFormat.Markdown },
        ".opml" => new[] { BrowserBookmarkFormat.Opml },
        _ => null
    };

    internal static byte[] Write(BrowserBookmarks bookmarks, BrowserBookmarkFormat format, BookmarkFindings findings, CancellationToken cancellationToken, OfficeOutputOptions? options = null) {
        if (format != BrowserBookmarkFormat.ChromiumJson) AddExtraRootLoss(bookmarks, findings);
        return format switch {
            BrowserBookmarkFormat.NetscapeHtml => NetscapeBookmarkWriter.Write(bookmarks, findings, cancellationToken),
            BrowserBookmarkFormat.ChromiumJson => ChromiumBookmarkWriter.Write(bookmarks, findings, cancellationToken),
            BrowserBookmarkFormat.FirefoxJson => FirefoxBookmarkWriter.Write(bookmarks, findings, cancellationToken),
            BrowserBookmarkFormat.FirefoxJsonLz4 => MozillaLz4.Encode(FirefoxBookmarkWriter.Write(bookmarks, findings, cancellationToken), cancellationToken),
            BrowserBookmarkFormat.Csv => Csv(bookmarks, findings, cancellationToken, options),
            BrowserBookmarkFormat.Markdown => Markdown(bookmarks, findings, cancellationToken),
            BrowserBookmarkFormat.Opml => Opml(bookmarks, findings, cancellationToken),
            _ => throw new NotSupportedException($"{format} bookmarks can't be written.")
        };
    }

    private static byte[] Csv(BrowserBookmarks bookmarks, BookmarkFindings findings, CancellationToken cancellationToken, OfficeOutputOptions? options) {
        string[] columns = { "Folder", "Title", "Url", "Added", "Modified", "Tags", "Keyword", "Description" };
        CsvSaveOptions settings = CsvProfiles.CreateSaveOptions(CsvProfile.Spreadsheet);
        var text = new StringWriter(CultureInfo.InvariantCulture);
        using (CsvRowWriter rows = CsvDocument.CreateWriter(text, new CsvWriterOptions(settings))) {
            foreach (BrowserBookmarkNode node in bookmarks.Nodes()) {
                cancellationToken.ThrowIfCancellationRequested();
                if (node is not BrowserBookmark bookmark) {
                    if (node is BrowserBookmarkSeparator) findings.Add("A CSV table has no separators", OfficeConversionLossKind.Omission, node);
                    else if (((BrowserBookmarkFolder)node).Children.Count == 0) findings.Add("A CSV table has no empty folders", OfficeConversionLossKind.Omission, node);
                    continue;
                }
                var row = new[] {
                    bookmark.FolderPath, bookmark.Title, bookmark.Url, Date(bookmark.Added), Date(bookmark.Modified),
                    string.Join(", ", bookmark.Tags), bookmark.Keyword, bookmark.Description
                };
                // A spreadsheet would run a title or address that looks like a formula.
                if (row.Any(IsFormula))
                    findings.Add("Text that starts like a formula gets a leading apostrophe", OfficeConversionLossKind.Approximation, node);
                rows.WriteTextRow(columns, row);
                // Every row repeats the names of its folders, so a small file can make a very large table.
                if (options != null) OfficeBoundedDocumentSave.EnsureWithinLimit(text.GetStringBuilder().Length, options);
                findings.AddNativeLoss(node, "CSV files");
            }
            // The writer starts a table with its first row.
            if (!rows.HasRows) text.Write(string.Join(",", columns) + settings.NewLine);
        }
        byte[] body = new UTF8Encoding(false).GetBytes(BookmarkText.Valid(text.ToString()));
        return Encoding.UTF8.GetPreamble().Concat(body).ToArray();
    }

    /// <summary>Reports the bookmarks in folders only the source browser has, which stay in its own file.</summary>
    internal static void AddExtraRootLoss(BrowserBookmarks bookmarks, BookmarkFindings findings) {
        foreach (KeyValuePair<string, JsonData> root in bookmarks.Chromium?.ExtraRoots ?? Array.Empty<KeyValuePair<string, JsonData>>())
            findings.Add($"Bookmarks in the browser's own \"{root.Key}\" folder are left out", OfficeConversionLossKind.Omission, count: ChromiumBookmarkReader.CountBookmarks(root.Value));
    }

    // The texts the CSV writer's spreadsheet profile prefixes.
    private static bool IsFormula(string? value) => value?.TrimStart(' ') is { Length: > 0 } text && text[0] is ('=' or '+' or '-' or '@' or '\t' or '\r' or '\n');

    private static string? Date(DateTimeOffset? value) => value is { } date ? BookmarkText.Iso(date) : null;

    private static byte[] Markdown(BrowserBookmarks bookmarks, BookmarkFindings findings, CancellationToken cancellationToken) {
        var text = new StringBuilder("# Bookmarks\n");
        foreach (BrowserBookmarkFolder root in bookmarks.Roots.Where(static root => root.Children.Count > 0)) {
            text.Append("\n## ").Append(BookmarkMarkdown.Text(root.Title)).Append("\n\n");
            MarkdownItems(root, 0, text, findings, cancellationToken);
        }
        return new UTF8Encoding(false).GetBytes(BookmarkText.Valid(text.ToString()));
    }

    private static void MarkdownItems(BrowserBookmarkFolder folder, int depth, StringBuilder text, BookmarkFindings findings, CancellationToken cancellationToken) {
        foreach (BrowserBookmarkNode node in folder.Children) {
            cancellationToken.ThrowIfCancellationRequested();
            if (node is BrowserBookmarkSeparator) {
                findings.Add("The Markdown list has no separators", OfficeConversionLossKind.Omission, node);
                continue;
            }
            text.Append(' ', depth * 2).Append("- ");
            if (node is BrowserBookmark bookmark) {
                text.Append(BookmarkMarkdown.Link(bookmark.Title, bookmark.Url));
                if (!string.IsNullOrEmpty(bookmark.Description)) text.Append(": ").Append(BookmarkMarkdown.Text(bookmark.Description!));
                text.Append('\n');
                if (bookmark.Tags.Count > 0) findings.Add("The Markdown list has no tags", OfficeConversionLossKind.Omission, node);
                if (!string.IsNullOrEmpty(bookmark.Keyword)) findings.Add("The Markdown list has no bookmark keywords", OfficeConversionLossKind.Omission, node);
            } else {
                text.Append("**").Append(BookmarkMarkdown.Text(node.Title.Trim().Length == 0 ? "(no name)" : node.Title.Trim())).Append("**\n");
                MarkdownItems((BrowserBookmarkFolder)node, depth + 1, text, findings, cancellationToken);
            }
            if (node.Added != null || node.Modified != null) findings.Add("The Markdown list has no dates", OfficeConversionLossKind.Omission, node);
            findings.AddNativeLoss(node, "Markdown lists");
        }
    }

    private static byte[] Opml(BrowserBookmarks bookmarks, BookmarkFindings findings, CancellationToken cancellationToken) {
        OpmlDocument document = OpmlDocument.Create();
        document.Head.Title = "Bookmarks";
        foreach (BrowserBookmarkFolder root in bookmarks.Roots.Where(static root => root.Children.Count > 0))
            OpmlItems(root, document.AddOutline(OpmlText(root.Title, root, findings)), findings, cancellationToken);
        return document.ToBytes(null, cancellationToken);
    }

    private static void OpmlItems(BrowserBookmarkFolder folder, OpmlOutline parent, BookmarkFindings findings, CancellationToken cancellationToken) {
        foreach (BrowserBookmarkNode node in folder.Children) {
            cancellationToken.ThrowIfCancellationRequested();
            if (node is BrowserBookmarkSeparator) {
                findings.Add("OPML has no separators", OfficeConversionLossKind.Omission, node);
                continue;
            }
            OpmlOutline outline = parent.AddChild(OpmlText(node.Title, node, findings));
            if (node.Added is { } added) outline.Created = added.UtcDateTime.ToString("r", CultureInfo.InvariantCulture);
            if (node.Modified != null) findings.Add("OPML has no change dates", OfficeConversionLossKind.Omission, node);
            findings.AddNativeLoss(node, "OPML files");
            if (node is BrowserBookmarkFolder nested) {
                OpmlItems(nested, outline, findings, cancellationToken);
                continue;
            }
            var bookmark = (BrowserBookmark)node;
            outline.Url = OpmlText(bookmark.Url, node, findings);
            // The link type stands for a web address; readers open it.
            if (BookmarkText.Scheme(bookmark.Url) is "http" or "https") outline.Type = "link";
            if (!string.IsNullOrEmpty(bookmark.Description)) outline.Description = OpmlText(bookmark.Description!, node, findings);
            if (bookmark.Tags.Count > 0) {
                if (bookmark.Tags.Any(static tag => tag.IndexOfAny(new[] { ',', '/' }) >= 0))
                    findings.Add("OPML categories use commas and slashes themselves, so those in tags become spaces", OfficeConversionLossKind.Approximation, node);
                outline.Category = OpmlText(string.Join(",", bookmark.Tags.Select(static tag => tag.Replace(',', ' ').Replace('/', ' '))), node, findings);
            }
            if (!string.IsNullOrEmpty(bookmark.Keyword)) findings.Add("OPML has no bookmark keywords", OfficeConversionLossKind.Omission, node);
        }
    }

    private static string OpmlText(string text, BrowserBookmarkNode node, BookmarkFindings findings) {
        string printable = BookmarkText.Printable(BookmarkText.Valid(text));
        if (printable.Length != text.Length) findings.Add("Control characters are removed", OfficeConversionLossKind.Omission, node);
        return printable;
    }
}

/// <summary>Writes bookmark text into Markdown so that none of it acts as markup.</summary>
internal static class BookmarkMarkdown {
    private static readonly HashSet<string> LinkedSchemes = new(StringComparer.Ordinal) { "http", "https", "ftp", "mailto" };

    /// <summary>Escapes every ASCII punctuation character, which CommonMark allows, and joins lines.</summary>
    internal static string Text(string text) {
        var escaped = new StringBuilder(text.Length + 8);
        foreach (char character in text.Trim()) {
            if (char.IsControl(character) || character is '\u2028' or '\u2029') {
                escaped.Append(' ');
                continue;
            }
            // Plain sentence marks stay readable; they mean nothing inside a line that already began.
            bool punctuation = character is > ' ' and < (char)127 && !char.IsLetterOrDigit(character);
            if (punctuation && character is not (',' or '\'' or '/' or '%' or ';' or '?')) escaped.Append('\\');
            escaped.Append(character);
        }
        return escaped.ToString();
    }

    /// <summary>A link for web and mail addresses. Others, such as <c>javascript:</c> and <c>data:</c>, are shown as code and can't be clicked.</summary>
    internal static string Link(string title, string url) {
        if (title.Trim().Length == 0) title = url;
        if (BookmarkText.Scheme(url) is not { } scheme || !LinkedSchemes.Contains(scheme)) return Text(title) + " " + Code(url);
        var target = new StringBuilder(url.Length + 8);
        foreach (char character in url) {
            if (char.IsControl(character) || character == ' ') target.Append('%').Append(((int)character).ToString("X2", CultureInfo.InvariantCulture));
            else if (character is '<' or '>' or '\\') target.Append('\\').Append(character);
            else target.Append(character);
        }
        return "[" + Text(title) + "](<" + target + ">)";
    }

    private static string Code(string text) {
        string line = new(text.Select(static character => char.IsControl(character) || character is '\u2028' or '\u2029' ? ' ' : character).ToArray());
        int longest = 0, run = 0;
        foreach (char character in line) longest = Math.Max(longest, run = character == '`' ? run + 1 : 0);
        string fence = new('`', longest + 1);
        return fence + " " + line + " " + fence;
    }
}
