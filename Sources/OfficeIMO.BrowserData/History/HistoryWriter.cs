using OfficeIMO.Csv;
using static OfficeIMO.BrowserData.JsonBookmarkFields;

namespace OfficeIMO.BrowserData;

/// <summary>The columns of an exported list. Values are text, numbers, true or false, times, or null.</summary>
internal sealed class HistoryTable<T> {
    internal HistoryTable(string name, string[] columns, Func<T, object?[]> values) => (Name, Columns, Values) = (name, columns, values);

    internal string Name { get; }
    internal string[] Columns { get; }
    internal Func<T, object?[]> Values { get; }

    internal JsonData Json(T item) {
        object?[] values = Values(item);
        var fields = new List<KeyValuePair<string, JsonData>>();
        for (int index = 0; index < values.Length; index++) {
            string name = char.ToLowerInvariant(Columns[index][0]) + Columns[index].Substring(1);
            if (values[index] is { } value) fields.Add(new KeyValuePair<string, JsonData>(name, value switch {
                bool flag => JsonData.CreateBoolean(flag),
                long number => JsonData.CreateNumber(number),
                decimal number => JsonData.CreateNumber(number),
                _ => JsonData.CreateString(HistoryWriter.Text(value)!)
            }));
        }
        return JsonData.CreateObject(fields);
    }
}

internal static class HistoryTable {
    internal static readonly HistoryTable<BrowserVisit> Visits = new("visits",
        new[] { "Time", "Url", "Title", "Type", "VisitCount", "DurationSeconds", "IsSynced", "IsHidden", "SourceUrl", "IsTyped" },
        static visit => new object?[] {
            visit.Time, visit.Url, visit.Title, visit.Type.ToString(), visit.VisitCount, visit.Duration is { } duration ? (decimal)duration.Ticks / TimeSpan.TicksPerSecond : null, visit.IsSynced, visit.IsHidden, visit.SourceUrl, visit.IsTyped
        });

    internal static readonly HistoryTable<BrowserDownload> Downloads = new("downloads",
        new[] { "Started", "Ended", "FileName", "Path", "Url", "State", "ReceivedBytes", "TotalBytes", "SourceUrl", "MimeType" },
        static download => new object?[] {
            download.Started, download.Ended, download.FileName, download.Path, download.Url, download.State.ToString(), download.ReceivedBytes, download.TotalBytes, download.SourceUrl, download.MimeType
        });
}

/// <summary>Writes a list entry by entry, so its length doesn't matter.</summary>
internal static class HistoryWriter {
    internal static readonly string[] Extensions = { ".csv", ".json", ".html", ".htm" };

    internal static BrowserHistoryFormat? FormatOf(string extension) => extension.ToLowerInvariant() switch {
        ".csv" => BrowserHistoryFormat.Csv,
        ".json" => BrowserHistoryFormat.Json,
        ".html" or ".htm" => BrowserHistoryFormat.Html,
        _ => null
    };

    internal static string? Text(object? value) => value switch {
        null => null,
        string text => text,
        bool flag => flag ? "true" : "false",
        DateTimeOffset time => BookmarkText.Iso(time),
        _ => Convert.ToString(value, CultureInfo.InvariantCulture)
    };

    internal static long Write<T>(HistoryTable<T> table, IEnumerable<T> items, Stream output, BrowserHistoryFormat format, BrowserKind browser, HistorySummary? summary, HistoryFindings findings) {
        using var text = new StreamWriter(output, new UTF8Encoding(encoderShouldEmitUTF8Identifier: format == BrowserHistoryFormat.Csv), 65536, leaveOpen: true) { NewLine = "\n" };
        return format switch {
            BrowserHistoryFormat.Csv => Csv(table, items, text, findings),
            BrowserHistoryFormat.Json => Json(table, items, text, browser),
            _ => Html(table, items, text, browser, summary, findings)
        };
    }

    internal static string?[] CsvRow(object?[] values, HistoryFindings findings) {
        string?[] row = values.Select(Text).ToArray();
        // A spreadsheet would run a title or address that looks like a formula.
        if (row.Any(BookmarkWriter.IsFormula)) findings.LikeFormula++;
        return row;
    }

    /// <summary>The values as text that is safe in HTML, which has no place for control characters.</summary>
    internal static string[] HtmlRow(object?[] values, HistoryFindings findings) {
        bool isShorter = false;
        string[] row = values.Select(value => {
            string text = Text(value) ?? string.Empty, printable = BookmarkText.Printable(text);
            isShorter |= printable.Length != text.Length;
            return printable.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace("\"", "&quot;");
        }).ToArray();
        if (isShorter) findings.WithControls++;
        return row;
    }

    private static long Csv<T>(HistoryTable<T> table, IEnumerable<T> items, TextWriter text, HistoryFindings findings) {
        CsvSaveOptions settings = CsvProfiles.CreateSaveOptions(CsvProfile.Spreadsheet);
        long count = 0;
        using CsvRowWriter rows = CsvDocument.CreateWriter(text, new CsvWriterOptions(settings));
        foreach (T item in items) {
            rows.WriteTextRow(table.Columns, CsvRow(table.Values(item), findings));
            count++;
        }
        // The writer starts a table with its first row.
        if (count == 0) text.Write(string.Join(",", table.Columns) + settings.NewLine);
        return count;
    }

    private static long Json<T>(HistoryTable<T> table, IEnumerable<T> items, TextWriter text, BrowserKind browser) {
        long count = 0;
        text.Write("{\"browser\":\"" + browser + "\",\"" + table.Name + "\":[");
        foreach (T item in items) {
            text.Write(count++ == 0 ? "\n" : ",\n");
            text.Write(table.Json(item).ToString());
        }
        text.Write("\n]}\n");
        return count;
    }

    private static long Html<T>(HistoryTable<T> table, IEnumerable<T> items, TextWriter text, BrowserKind browser, HistorySummary? summary, HistoryFindings findings) {
        string title = browser + (table.Name == "visits" ? " history" : " downloads");
        text.Write("<!DOCTYPE html>\n<html lang=\"en\">\n<head>\n<meta charset=\"utf-8\">\n"
            + "<meta http-equiv=\"Content-Security-Policy\" content=\"default-src 'none'; style-src 'unsafe-inline'\">\n<meta name=\"referrer\" content=\"no-referrer\">\n"
            + "<meta name=\"viewport\" content=\"width=device-width\">\n<title>" + title + "</title>\n"
            + "<style>body{font:14px system-ui,sans-serif;margin:2em}table{border-collapse:collapse;margin-bottom:2em}th,td{border:1px solid #ccc;padding:4px 8px;text-align:left;vertical-align:top;overflow-wrap:anywhere}th{background:#f3f3f3}</style>\n"
            + "</head>\n<body>\n<h1>" + title + "</h1>\n");
        if (summary != null) {
            // What is missing here is counted with the visits below.
            var counted = new HistoryFindings();
            text.Write("<h2>Most visited sites</h2>\n");
            HtmlTable(text, new[] { "Site", "Visits", "First visit", "Last visit" }, summary.TopSites(20).Select(static site => new object?[] { site.Host, site.VisitCount, site.FirstVisit, site.LastVisit }), counted);
            text.Write("<h2>Visits per day</h2>\n");
            HtmlTable(text, new[] { "Day", "Visits", "Sites" }, summary.Days().Select(static day => new object?[] { day.Date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture), day.VisitCount, day.SiteCount }), counted);
            text.Write("<h2>All visits</h2>\n");
        }
        long count = HtmlTable(text, table.Columns, items.Select(table.Values), findings);
        text.Write("</body>\n</html>\n");
        return count;
    }

    private static long HtmlTable(TextWriter text, string[] columns, IEnumerable<object?[]> rows, HistoryFindings findings) {
        text.Write("<table>\n<tr>" + string.Concat(columns.Select(static column => "<th>" + column + "</th>")) + "</tr>\n");
        long count = 0;
        foreach (object?[] row in rows) {
            string[] cells = HtmlRow(row, findings);
            text.Write("<tr>");
            for (int index = 0; index < row.Length; index++) {
                string value = cells[index];
                text.Write("<td>");
                if (columns[index] is "Url" or "SourceUrl" && row[index] is string address && BookmarkText.Scheme(address) is "http" or "https") text.Write("<a href=\"" + value + "\">" + value + "</a>");
                else text.Write(value);
                text.Write("</td>");
            }
            text.Write("</tr>\n");
            count++;
        }
        text.Write("</table>\n");
        return count;
    }
}
