using System.Runtime.ExceptionServices;

namespace OfficeIMO.BrowserData;

/// <summary>History in a browser's SQLite database. Only the tables named in the subclasses are read.</summary>
internal abstract class DatabaseHistory : HistorySource {
    private readonly Dictionary<long, HistoryPage?> _pages = new();

    private protected DatabaseHistory(SqliteDatabase database) => Database = database;

    private protected SqliteDatabase Database { get; }

    /// <summary>The database file in the profile, whose history this browser keeps.</summary>
    internal static HistorySource Open(BrowserProfile profile, BrowserHistoryLoadOptions options, CancellationToken cancellationToken) {
        string path = profile.FileIn(FileName(profile.Browser));
        if (!File.Exists(path)) throw new FileNotFoundException("The profile has no history yet.", path);
        SqliteDatabase database = SqliteSnapshot.Open(path, options.MaxInputBytes, cancellationToken);
        try {
            HistorySource source = profile.Browser switch {
                BrowserKind.Firefox => new FirefoxHistory(database),
                BrowserKind.Safari => new SafariHistory(database, profile.FileIn(SafariHistory.DownloadsFile), options.MaxInputBytes, cancellationToken),
                _ => new ChromiumHistory(database)
            };
            return source;
        } catch {
            database.Dispose();
            throw;
        }
    }

    internal static string FileName(BrowserKind browser) => browser switch {
        BrowserKind.Firefox => FirefoxHistory.DatabaseFile,
        BrowserKind.Safari => "History.db",
        _ => "History"
    };

    private protected SqliteTable Table(string name) =>
        Database.Find(name) ?? throw new InvalidDataException($"The browser's database has no table '{name}'.");

    /// <summary>Finds a row of a table that not every version of the browser has.</summary>
    private protected SqliteRow? Find(string table, long rowId) => Database.Find(table) is { } found ? Database.Find(found, rowId) : null;

    /// <summary>The page a visit points to. Visits to one page follow each other often, so the last ones are kept.</summary>
    private protected HistoryPage? Page(SqliteTable table, long? id, Func<SqliteRow, HistoryPage?> read) {
        if (id is not { } rowId) return null;
        lock (_pages) {
            if (_pages.TryGetValue(rowId, out HistoryPage? known)) return known;
            if (_pages.Count >= 4096) _pages.Clear();
            return _pages[rowId] = Database.Find(table, rowId) is { } row ? read(row) : null;
        }
    }

    /// <summary>The address of the page of an earlier visit, or null when the browser no longer knows it.</summary>
    private readonly Dictionary<long, HistoryPage?> _sources = new();

    private protected string? Source(HistoryFilter filter, SqliteTable visits, long visit, Func<SqliteRow, HistoryPage?> page) {
        lock (_sources) {
            if (!_sources.TryGetValue(visit, out HistoryPage? source)) {
                if (_sources.Count >= 4096) _sources.Clear();
                source = Database.Find(visits, visit) is { } row ? page(row) : null;
                _sources.Add(visit, source);
            }
            return source?.Address(filter);
        }
    }

    public override void Dispose() => Database.Dispose();
}

/// <summary>A page that visits point to.</summary>
internal sealed class HistoryPage {
    internal HistoryPage(string url, string? title, long visitCount, bool isHidden) => (Url, Title, VisitCount, IsHidden) = (url, BookmarkText.Valid(title ?? string.Empty), visitCount, isHidden);

    private Tuple<HistoryFilter, string?>? _address;
    private string? _host;

    internal string Url { get; }
    internal string Host => _host ??= HistoryAddress.Host(BookmarkText.Valid(Url));
    internal string Title { get; }
    internal long VisitCount { get; }
    internal bool IsHidden { get; }

    /// <summary>The address to show, or null when the filter leaves the page out. It is worked out once for all visits to the page.</summary>
    internal string? Address(HistoryFilter filter) {
        Tuple<HistoryFilter, string?>? known = _address;
        if (known?.Item1 != filter) _address = known = Tuple.Create(filter, filter.IncludesPage(this) ? filter.Address(Url) : null);
        return known!.Item2;
    }
}

/// <summary>The <c>History</c> database of Chrome, Edge, Brave and other Chromium browsers.</summary>
internal sealed class ChromiumHistory : DatabaseHistory {
    // Flags above the transition type. A redirect chain has one visit per address, and the last one carries this.
    private const long ChainEnd = 0x20000000, FromAddressBar = 0x02000000, BackOrForward = 0x01000000;

    internal ChromiumHistory(SqliteDatabase database) : base(database) { }

    internal override IEnumerable<BrowserVisit> Visits(HistoryFilter filter, HistoryFindings findings, CancellationToken cancellationToken) {
        SqliteTable visits = Table("visits");
        foreach (SqliteRow row in Database.Rows(visits, cancellationToken)) {
            DateTimeOffset? time = BookmarkText.FromWindowsMicroseconds(row.Integer("visit_time") ?? 0);
            if (!filter.Includes(time)) continue;
            HistoryPage? page = Visited(row);
            if (page == null) {
                findings.WithoutPage++;
                continue;
            }
            if (page.Address(filter) is not { } shown) continue;
            long? stored = row.Integer("transition");
            long transition = stored ?? 0, kind = transition & 0xFF;
            long duration = row.Integer("visit_duration") ?? 0;
            BrowserVisitType type = Type(kind);
            yield return new BrowserVisit(shown, page) {
                Title = page.Title,
                Time = time,
                VisitCount = page.VisitCount,
                Type = type,
                SourceUrl = filter.ReadsSources ? Source(filter, visits, row, stored == null ? BrowserVisitType.Unknown : type) : null,
                IsTyped = stored == null || type == BrowserVisitType.Unknown ? null
                    : type != BrowserVisitType.Search && (transition & BackOrForward) == 0 && (type == BrowserVisitType.Typed || (transition & FromAddressBar) != 0),
                // Older versions list synced visits in this table; newer ones name the device they came from.
                IsSynced = row.Text("originator_cache_guid") is { Length: > 0 } || Find("visit_source", row.RowId)?.Integer("source") == 0,
                IsHidden = page.IsHidden || (transition & ChainEnd) == 0 || kind is 3 or 4 or 10,
                Duration = duration > 0 && duration < TimeSpan.MaxValue.Ticks / 10 ? TimeSpan.FromTicks(duration * 10) : null
            };
        }
    }

    private HistoryPage? Visited(SqliteRow visit) => Page(Table("urls"), visit.Integer("url"), static url => url.Text("url") is { } address
        ? new HistoryPage(address, url.Text("title"), url.Integer("visit_count") ?? 0, url.Integer("hidden") is not (null or 0)) : null);

    // A page opened in a new tab has the visit it was opened from in a column of its own. The address of a page outside this
    // history, such as one in another app, is stored as text.
    private string? Source(HistoryFilter filter, SqliteTable visits, SqliteRow row, BrowserVisitType type) {
        long? from = row.Integer("from_visit"), opener = row.Integer("opener_visit");
        if (from is > 0) return Source(filter, visits, from.Value, Visited);
        if (opener is > 0) return Source(filter, visits, opener.Value, Visited);
        if (row.Text("external_referrer_url") is { Length: > 0 } outside) return filter.Source(outside);
        // Without a source, a link still came from a page, only the browser doesn't say which.
        return from == 0 && type is BrowserVisitType.Typed or BrowserVisitType.Bookmark or BrowserVisitType.Search or BrowserVisitType.StartPage ? string.Empty : null;
    }

    // ui/base/page_transition_types.h
    private static BrowserVisitType Type(long transition) => transition switch {
        0 => BrowserVisitType.Link,
        1 => BrowserVisitType.Typed,
        2 => BrowserVisitType.Bookmark,
        3 or 4 => BrowserVisitType.Embedded,
        5 or 9 or 10 => BrowserVisitType.Search,
        6 => BrowserVisitType.StartPage,
        7 => BrowserVisitType.FormSubmit,
        8 => BrowserVisitType.Reload,
        _ => BrowserVisitType.Unknown
    };

    internal override IEnumerable<BrowserDownload> Downloads(HistoryFilter filter, HistoryFindings findings, CancellationToken cancellationToken) {
        if (Database.Find("downloads") is not { } downloads) yield break;
        // Each redirect has a row. The first one was asked for, and the last one is the address the file came from.
        var addresses = new Dictionary<long, (long FirstIndex, string First, long LastIndex, string Last)>();
        if (Database.Find("downloads_url_chains") is { } chains) {
            foreach (SqliteRow row in Database.Rows(chains, cancellationToken)) {
                if (row.Integer("id") is not { } id || row.Integer("chain_index") is not { } index || row.Text("url") is not { } url) continue;
                if (!addresses.TryGetValue(id, out var known)) known = (index, url, index, url);
                if (index < known.FirstIndex) (known.FirstIndex, known.First) = (index, url);
                if (index > known.LastIndex) (known.LastIndex, known.Last) = (index, url);
                addresses[id] = known;
            }
        }
        foreach (SqliteRow row in Database.Rows(downloads, cancellationToken)) {
            DateTimeOffset? started = BookmarkText.FromWindowsMicroseconds(row.Integer("start_time") ?? 0);
            string url = string.Empty, first = string.Empty;
            if (row.Integer("id") is { } id && addresses.TryGetValue(id, out var chain)) (url, first) = (chain.Last, chain.First);
            if (!filter.Includes(started) || !filter.IncludesAddress(url)) continue;
            long? received = row.Integer("received_bytes"), total = row.Integer("total_bytes");
            string? target = row.Text("target_path"), source = row.Text("tab_url"), mime = row.Text("mime_type");
            // A tab that was opened for the download shows the download's own address.
            if (string.IsNullOrEmpty(source) || source == url || source == first) source = row.Text("referrer");
            yield return new BrowserDownload(filter.Address(url), BookmarkText.Valid((string.IsNullOrEmpty(target) ? row.Text("current_path") : target) ?? string.Empty)) {
                Started = started,
                Ended = BookmarkText.FromWindowsMicroseconds(row.Integer("end_time") ?? 0),
                ReceivedBytes = received >= 0 ? received : null,
                // The browser stores 0 when the server didn't send a size.
                TotalBytes = total > 0 || total == 0 && received == 0 ? total : null,
                SourceUrl = filter.Source(source),
                MimeType = string.IsNullOrEmpty(mime) ? null : BookmarkText.Valid(mime!),
                State = row.Integer("state") switch {
                    0 => BrowserDownloadState.InProgress,
                    1 => BrowserDownloadState.Complete,
                    2 => BrowserDownloadState.Canceled,
                    3 or 4 => BrowserDownloadState.Failed,
                    _ => BrowserDownloadState.Unknown
                }
            };
        }
    }
}

/// <summary>The <c>places.sqlite</c> database of Firefox, which holds bookmarks, history and downloads.</summary>
internal sealed class FirefoxHistory : DatabaseHistory {
    internal const string DatabaseFile = "places.sqlite";
    private const string DownloadFile = "downloads/destinationFileURI", DownloadDetails = "downloads/metaData";

    internal FirefoxHistory(SqliteDatabase database) : base(database) { }

    internal override IEnumerable<BrowserVisit> Visits(HistoryFilter filter, HistoryFindings findings, CancellationToken cancellationToken) {
        SqliteTable visits = Table("moz_historyvisits");
        foreach (SqliteRow row in Database.Rows(visits, cancellationToken)) {
            DateTimeOffset? time = BookmarkText.FromUnixMicroseconds(row.Integer("visit_date") ?? 0);
            if (!filter.Includes(time)) continue;
            HistoryPage? page = Place(row.Integer("place_id"));
            if (page == null) {
                findings.WithoutPage++;
                continue;
            }
            if (page.Address(filter) is not { } shown) continue;
            long kind = row.Integer("visit_type") ?? 0;
            BrowserVisitType type = Type(kind);
            yield return new BrowserVisit(shown, page) {
                Title = page.Title,
                Time = time,
                VisitCount = page.VisitCount,
                Type = type,
                SourceUrl = filter.ReadsSources ? Source(filter, visits, row.Integer("from_visit"), type) : null,
                IsTyped = type == BrowserVisitType.Unknown ? null : type == BrowserVisitType.Typed,
                // Firefox marks the pages that only redirect.
                IsHidden = page.IsHidden || kind is 4 or 8
            };
        }
    }

    private HistoryPage? Place(long? id) => Page(Table("moz_places"), id, static place => place.Text("url") is { } address
        ? new HistoryPage(address, place.Text("title"), place.Integer("visit_count") ?? 0, place.Integer("hidden") is not (null or 0)) : null);

    // Without a source, a link still came from a page, only the browser doesn't say which.
    private string? Source(HistoryFilter filter, SqliteTable visits, long? from, BrowserVisitType type) =>
        from is > 0 ? Source(filter, visits, from.Value, visit => Place(visit.Integer("place_id")))
            : from == 0 && type is BrowserVisitType.Typed or BrowserVisitType.Bookmark ? string.Empty : null;

    // toolkit/components/places/nsINavHistoryService.idl
    private static BrowserVisitType Type(long kind) => kind switch {
        1 => BrowserVisitType.Link,
        2 => BrowserVisitType.Typed,
        3 => BrowserVisitType.Bookmark,
        4 or 8 => BrowserVisitType.Embedded,
        5 or 6 => BrowserVisitType.Redirect,
        7 => BrowserVisitType.Download,
        9 => BrowserVisitType.Reload,
        _ => BrowserVisitType.Unknown
    };

    internal override IEnumerable<BrowserDownload> Downloads(HistoryFilter filter, HistoryFindings findings, CancellationToken cancellationToken) {
        if (Database.Find("moz_annos") is not { } notes || Database.Find("moz_anno_attributes") is not { } names) yield break;
        long file = 0, details = 0;
        foreach (SqliteRow row in Database.Rows(names, cancellationToken)) {
            if (row.Text("name") == DownloadFile) file = row.RowId;
            else if (row.Text("name") == DownloadDetails) details = row.RowId;
        }
        if (file == 0) yield break;
        var found = new List<(long Place, string File, long Added)>();
        var described = new Dictionary<long, string>();
        foreach (SqliteRow row in Database.Rows(notes, cancellationToken)) {
            if (row.Integer("place_id") is not { } place || row.Text("content") is not { } content) continue;
            long? name = row.Integer("anno_attribute_id");
            if (name == file) found.Add((place, content, row.Integer("dateAdded") ?? 0));
            else if (name == details && details != 0) described[place] = content;
        }
        if (found.Count == 0) yield break;
        // The start is the last visit of the download type.
        var visited = found.Select(static item => item.Place).Distinct().ToDictionary(static place => place, static _ => (Date: 0L, From: (long?)null));
        SqliteTable visits = Table("moz_historyvisits");
        foreach (SqliteRow row in Database.Rows(visits, cancellationToken)) {
            if (row.Integer("visit_type") == 7 && row.Integer("place_id") is { } place && visited.TryGetValue(place, out var last) && row.Integer("visit_date") is { } date && date > last.Date)
                visited[place] = (date, row.Integer("from_visit"));
        }
        foreach (var (place, address, added) in found) {
            cancellationToken.ThrowIfCancellationRequested();
            DateTimeOffset? started = BookmarkText.FromUnixMicroseconds(visited[place].Date > 0 ? visited[place].Date : added);
            string url = Place(place)?.Url ?? string.Empty;
            if (!filter.Includes(started) || !filter.IncludesAddress(url)) continue;
            JsonData? data = described.TryGetValue(place, out string? text) ? Details(text) : null;
            long? size = data?.Whole("fileSize"), ended = data?.Whole("endTime");
            BrowserDownloadState state = data?.Whole("state") switch {
                0 or 4 => BrowserDownloadState.InProgress,
                1 => BrowserDownloadState.Complete,
                2 => BrowserDownloadState.Failed,
                3 => BrowserDownloadState.Canceled,
                6 or 8 or 9 => BrowserDownloadState.Blocked,
                _ => BrowserDownloadState.Unknown
            };
            yield return new BrowserDownload(filter.Address(url), BookmarkText.Valid(FilePath(address))) {
                Started = started,
                Ended = ended is > 0 and < long.MaxValue / 1000 ? BookmarkText.FromUnixMicroseconds(ended.Value * 1000) : null,
                TotalBytes = size >= 0 ? size : null,
                SourceUrl = Source(filter, visits, visited[place].From, BrowserVisitType.Download),
                ReceivedBytes = size >= 0 && state == BrowserDownloadState.Complete ? size : null,
                State = state
            };
        }
    }

    private static JsonData? Details(string text) {
        try {
            JsonData data = JsonData.Parse(text);
            return data.Kind == JsonDataKind.Object ? data : null;
        } catch (FormatException) {
            return null;
        }
    }

    /// <summary>The path in a <c>file:</c> address, in the form of the system it was made on.</summary>
    internal static string FilePath(string address) {
        const string start = "file://";
        if (!address.StartsWith(start, StringComparison.OrdinalIgnoreCase)) return address;
        string path = Uri.UnescapeDataString(address.Substring(start.Length));
        if (path.Length > 2 && path[0] == '/' && path[2] == ':') return path.Substring(1).Replace('/', '\\');
        // file://server/share
        return path.StartsWith("/", StringComparison.Ordinal) ? path : "\\\\" + path.Replace('/', '\\');
    }
}

/// <summary>Safari's <c>History.db</c> and its list of downloads.</summary>
internal sealed class SafariHistory : DatabaseHistory {
    internal const string DownloadsFile = "Downloads.plist";
    private static readonly DateTimeOffset AppleEpoch = new(2001, 1, 1, 0, 0, 0, TimeSpan.Zero);

    // Read when the history is opened, like the database, so that later changes don't show.
    private readonly byte[]? _downloads;
    private readonly ExceptionDispatchInfo? _problem;

    internal SafariHistory(SqliteDatabase database, string downloads, long maximumBytes, CancellationToken cancellationToken) : base(database) {
        try {
            using var stream = new FileStream(downloads, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
            _downloads = OfficeStreamReader.ReadAllBytes(stream, cancellationToken, maximumBytes);
        } catch (FileNotFoundException) {
            // Safari makes the file with the first download.
        } catch (Exception exception) when (exception is IOException or InvalidDataException or UnauthorizedAccessException) {
            // The visits can still be read. Asking for the downloads tells the problem.
            _problem = ExceptionDispatchInfo.Capture(exception);
        }
    }

    internal override IEnumerable<BrowserVisit> Visits(HistoryFilter filter, HistoryFindings findings, CancellationToken cancellationToken) {
        SqliteTable visits = Table("history_visits");
        foreach (SqliteRow row in Database.Rows(visits, cancellationToken)) {
            // Seconds since 2001. SQLite stores a whole number of them as an integer.
            DateTimeOffset? time = row.Real("visit_time") is { } seconds and > 0 and < 250_000_000_000 ? AppleEpoch.AddTicks((long)Math.Round(seconds * 1_000_000) * 10) : null;
            if (!filter.Includes(time)) continue;
            HistoryPage? page = Visited(row);
            if (page == null) {
                findings.WithoutPage++;
                continue;
            }
            if (page.Address(filter) is not { } shown) continue;
            yield return new BrowserVisit(shown, page) {
                Title = BookmarkText.Valid(row.Text("title") ?? string.Empty),
                Time = time,
                VisitCount = page.VisitCount,
                SourceUrl = filter.ReadsSources && row.Integer("redirect_source") is { } from ? Source(filter, visits, from, Visited) : null,
                IsSynced = row.Integer("origin") == 1,
                IsHidden = row.Integer("redirect_destination") != null
            };
        }
    }

    private HistoryPage? Visited(SqliteRow visit) => Page(Table("history_items"), visit.Integer("history_item"),
        static item => item.Text("url") is { } address ? new HistoryPage(address, null, item.Integer("visit_count") ?? 0, false) : null);

    internal override IEnumerable<BrowserDownload> Downloads(HistoryFilter filter, HistoryFindings findings, CancellationToken cancellationToken) {
        _problem?.Throw();
        if (_downloads == null) yield break;
        object? list = new PropertyListReader("DownloadEntryBookmarkBlob", 5_000_000, 16, cancellationToken).Read(_downloads);
        if (list is not Dictionary<string, object?> top || !top.TryGetValue("DownloadHistory", out object? history) || history is not List<object?> entries) yield break;
        foreach (Dictionary<string, object?> entry in entries.OfType<Dictionary<string, object?>>()) {
            cancellationToken.ThrowIfCancellationRequested();
            var started = entry.TryGetValue("DownloadEntryDateAddedKey", out object? added) ? added as DateTimeOffset? : null;
            var ended = entry.TryGetValue("DownloadEntryDateFinishedKey", out object? finished) ? finished as DateTimeOffset? : null;
            string url = entry.TryGetValue("DownloadEntryURL", out object? address) && address is string text ? text : string.Empty;
            if (!filter.Includes(started) || !filter.IncludesAddress(url)) continue;
            long? received = Size("DownloadEntryProgressBytesSoFar"), total = Size("DownloadEntryProgressTotalToLoad");
            yield return new BrowserDownload(filter.Address(url), entry.TryGetValue("DownloadEntryPath", out object? path) && path is string saved ? BookmarkText.Valid(saved) : string.Empty) {
                Started = started,
                Ended = ended,
                ReceivedBytes = received,
                TotalBytes = total > 0 || total == 0 && received == 0 ? total : null,
                State = ended == null ? BrowserDownloadState.Unknown : total > 0 && received < total ? BrowserDownloadState.Failed : BrowserDownloadState.Complete
            };

            long? Size(string name) => entry.TryGetValue(name, out object? value) && value is long size and >= 0 ? size : null;
        }
    }
}
