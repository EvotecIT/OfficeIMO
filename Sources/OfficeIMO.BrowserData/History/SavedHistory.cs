namespace OfficeIMO.BrowserData;

/// <summary>History in a backup: one JSON object per line, with the fields of the JSON export.</summary>
internal sealed class SavedHistory : HistorySource {
    private const decimal LongestSeconds = (decimal)long.MaxValue / TimeSpan.TicksPerSecond;
    private readonly byte[] _visits, _downloads;

    internal SavedHistory(byte[] visits, byte[] downloads) => (_visits, _downloads) = (visits, downloads);

    internal static byte[] Write<T>(HistoryTable<T> table, IEnumerable<T> items, out long count) {
        count = 0;
        using var output = new MemoryStream();
        using (var text = new StreamWriter(output, new UTF8Encoding(false), 65536, leaveOpen: true) { NewLine = "\n" }) {
            foreach (T item in items) {
                text.WriteLine(table.Json(item).ToString());
                count++;
            }
        }
        return output.ToArray();
    }

    internal override IEnumerable<BrowserVisit> Visits(HistoryFilter filter, HistoryFindings findings, CancellationToken cancellationToken) {
        foreach (JsonData line in Lines(_visits, cancellationToken)) {
            string url = line.Text("url") ?? string.Empty;
            DateTimeOffset? time = Date(line, "time");
            if (!filter.Includes(time) || !filter.IncludesAddress(url)) continue;
            yield return new BrowserVisit(filter.Address(url)) {
                Title = line.Text("title") ?? string.Empty,
                Time = time,
                Type = Enum.TryParse(line.Text("type"), out BrowserVisitType type) && OfficeRuntimeCompatibility.IsDefined(type) ? type : BrowserVisitType.Unknown,
                VisitCount = line.Whole("visitCount") ?? 0,
                Duration = line.TryGetProperty("durationSeconds", out JsonData duration) && duration.Kind == JsonDataKind.Number && duration.TryGetDecimal(out decimal seconds) && seconds is >= 0 and <= LongestSeconds
                    ? TimeSpan.FromTicks((long)(seconds * TimeSpan.TicksPerSecond)) : null,
                IsSynced = Flag(line, "isSynced"),
                IsHidden = Flag(line, "isHidden") == true,
                SourceUrl = filter.Source(line.Text("sourceUrl")),
                IsTyped = Flag(line, "isTyped")
            };
        }
    }

    internal override IEnumerable<BrowserDownload> Downloads(HistoryFilter filter, HistoryFindings findings, CancellationToken cancellationToken) {
        foreach (JsonData line in Lines(_downloads, cancellationToken)) {
            string url = line.Text("url") ?? string.Empty;
            DateTimeOffset? started = Date(line, "started");
            if (!filter.Includes(started) || !filter.IncludesAddress(url)) continue;
            yield return new BrowserDownload(filter.Address(url), line.Text("path") ?? string.Empty) {
                Started = started,
                Ended = Date(line, "ended"),
                State = Enum.TryParse(line.Text("state"), out BrowserDownloadState state) && OfficeRuntimeCompatibility.IsDefined(state) ? state : BrowserDownloadState.Unknown,
                ReceivedBytes = line.Whole("receivedBytes"),
                TotalBytes = line.Whole("totalBytes"),
                SourceUrl = filter.Source(line.Text("sourceUrl")),
                MimeType = line.Text("mimeType")
            };
        }
    }

    private static IEnumerable<JsonData> Lines(byte[] content, CancellationToken cancellationToken) {
        using var text = new StreamReader(new MemoryStream(content, writable: false), new UTF8Encoding(false, throwOnInvalidBytes: true));
        while (text.ReadLine() is { } line) {
            cancellationToken.ThrowIfCancellationRequested();
            JsonData data = JsonMembers.Parse(line);
            yield return data.Kind == JsonDataKind.Object ? data : throw new InvalidDataException("The backup's history is damaged.");
        }
    }

    private static DateTimeOffset? Date(JsonData data, string name) => DateTimeOffset.TryParse(data.Text(name), CultureInfo.InvariantCulture,
        DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal, out DateTimeOffset date) ? date : null;

    private static bool? Flag(JsonData data, string name) => data.TryGetProperty(name, out JsonData value) && value.Kind == JsonDataKind.Boolean ? value.GetBoolean() : null;

    public override void Dispose() { }
}
