namespace OfficeIMO.BrowserData;

/// <summary>The visited pages and downloads of one browser profile.</summary>
/// <remarks>
/// This works on a copy made when the history was opened, so the browser may go on. For a profile the copy is a temporary file
/// that only the current user can read and that disappears with <see cref="Dispose"/>. History can't be written back to a browser.
/// </remarks>
public sealed partial class BrowserHistory : IDisposable {
    private readonly HistorySource _source;
    private readonly BrowserHistoryLoadOptions _options;
    private bool _isDisposed;

    internal BrowserHistory(BrowserKind browser, HistorySource source, BrowserHistoryLoadOptions options) =>
        (Browser, _source, _options) = (browser, source, options);

    /// <summary>The browser the history is from.</summary>
    public BrowserKind Browser { get; }

    /// <summary>
    /// What the last finished <see cref="GetVisits"/> or <see cref="GetDownloads"/> left out besides the filters, such as visits
    /// whose page the browser no longer knows. Empty before the first one ends. An export has this in its own report.
    /// </summary>
    public IReadOnlyList<OfficeDiagnostic> Diagnostics { get; private set; } = Array.Empty<OfficeDiagnostic>();

    /// <summary>Reads the visits one after another, in the order the browser stored them. Synced ones can be out of order.</summary>
    /// <remarks>
    /// Only the filters of <see cref="BrowserHistoryLoadOptions"/> leave visits out, and the rare entry whose page the browser no
    /// longer knows. <see cref="Diagnostics"/> says how many of those there were.
    /// </remarks>
    /// <param name="cancellationToken">Cancels the reading.</param>
    /// <exception cref="OfficeInvalidFileException">The database is damaged. It is thrown while the visits are read.</exception>
    public IEnumerable<BrowserVisit> GetVisits(CancellationToken cancellationToken = default) {
        ThrowIfDisposed();
        return Reported(findings => Visits(findings, cancellationToken));
    }

    /// <summary>Reads the download list, in the order the browser stored it.</summary>
    /// <remarks>Firefox keeps only the last download of each address.</remarks>
    /// <param name="cancellationToken">Cancels the reading.</param>
    /// <exception cref="OfficeInvalidFileException">The database is damaged. It is thrown while the downloads are read.</exception>
    public IEnumerable<BrowserDownload> GetDownloads(CancellationToken cancellationToken = default) {
        ThrowIfDisposed();
        return Reported(findings => Downloads(findings, cancellationToken));
    }

    /// <summary>Counts visits per site, the most visited first.</summary>
    /// <remarks>Visits with <see cref="BrowserVisit.IsHidden"/> and addresses without a host don't count.</remarks>
    /// <param name="count">Number of sites to return.</param>
    /// <param name="cancellationToken">Cancels the count.</param>
    public IReadOnlyList<BrowserSiteVisits> GetTopSites(int count = 20, CancellationToken cancellationToken = default) {
        ArgumentOutOfRangeException.ThrowIfLessThan(count, 1);
        var summary = new HistorySummary(TimeZoneInfo.Utc);
        Count(summary, cancellationToken);
        return summary.TopSites(count);
    }

    /// <summary>Counts visits per day, in order. Days without visits are left out.</summary>
    /// <remarks>Visits with <see cref="BrowserVisit.IsHidden"/> or without a time don't count.</remarks>
    /// <param name="timeZone">The time zone whose days count, or null for the one of this computer.</param>
    /// <param name="cancellationToken">Cancels the count.</param>
    public IReadOnlyList<BrowserDailyVisits> GetDailyVisits(TimeZoneInfo? timeZone = null, CancellationToken cancellationToken = default) {
        var summary = new HistorySummary(timeZone ?? TimeZoneInfo.Local);
        Count(summary, cancellationToken);
        return summary.Days();
    }

    // Counting needs no source pages, which take a search in the database for each visit.
    private void Count(HistorySummary summary, CancellationToken cancellationToken) {
        ThrowIfDisposed();
        var filter = new HistoryFilter(_options, readsSources: false);
        foreach (BrowserVisit visit in Reported(findings => Guarded(_source.Visits(filter, findings, cancellationToken)))) summary.Add(visit);
    }

    /// <summary>Closes and deletes the temporary copy.</summary>
    public void Dispose() {
        _isDisposed = true;
        _source.Dispose();
    }

    internal IEnumerable<BrowserVisit> Visits(HistoryFindings findings, CancellationToken cancellationToken) =>
        Guarded(_source.Visits(new HistoryFilter(_options), findings, cancellationToken));

    internal IEnumerable<BrowserDownload> Downloads(HistoryFindings findings, CancellationToken cancellationToken) =>
        Guarded(_source.Downloads(new HistoryFilter(_options), findings, cancellationToken));

    // The caller may enumerate one result several times, and each time counts from zero.
    private IEnumerable<T> Reported<T>(Func<HistoryFindings, IEnumerable<T>> read) {
        var findings = new HistoryFindings();
        foreach (T item in read(findings)) yield return item;
        Diagnostics = findings.Diagnostics.ToArray();
    }

    private void ThrowIfDisposed() {
        if (_isDisposed) throw new ObjectDisposedException(nameof(BrowserHistory));
    }

    // Damage shows up while rows are read, long after the profile was opened.
    private IEnumerable<T> Guarded<T>(IEnumerable<T> items) {
        ThrowIfDisposed();
        return Read();

        IEnumerable<T> Read() {
            using IEnumerator<T> reader = items.GetEnumerator();
            while (true) {
                ThrowIfDisposed();
                if (!OfficeInvalidFile.Read(BrowserBookmarks.LimitOwner, reader.MoveNext)) yield break;
                yield return reader.Current;
            }
        }
    }
}

/// <summary>Counts entries that a source couldn't give back complete.</summary>
internal sealed class HistoryFindings {
    internal const string Format = "Browser history";

    internal int WithoutPage { get; set; }

    internal int LikeFormula { get; set; }

    internal int WithControls { get; set; }

    internal IEnumerable<OfficeDiagnostic> Diagnostics {
        get {
            if (WithoutPage > 0) yield return Diagnostic("Visits whose page the browser no longer knows are left out", WithoutPage, OfficeConversionLossKind.Omission);
            if (WithControls > 0) yield return Diagnostic("Control characters are removed", WithControls, OfficeConversionLossKind.Omission);
            if (LikeFormula > 0) yield return Diagnostic("Text that starts like a formula gets a leading apostrophe", LikeFormula, OfficeConversionLossKind.Approximation);
        }
    }

    private static OfficeDiagnostic Diagnostic(string message, int count, OfficeConversionLossKind kind) =>
        BookmarkFindings.Diagnostic(message + " (" + count.ToString(CultureInfo.InvariantCulture) + (count == 1 ? " item)." : " items)."), kind, format: Format);
}

/// <summary>Applies the caller's filters. Times are checked first, because they need no further reading.</summary>
internal sealed class HistoryFilter {
    private readonly BrowserHistoryLoadOptions _options;

    internal HistoryFilter(BrowserHistoryLoadOptions options, bool readsSources = true) => (_options, ReadsSources) = (options, readsSources);

    internal bool ReadsSources { get; }

    internal bool Includes(DateTimeOffset? time) =>
        _options.Since == null && _options.Before == null || time is { } value && !(value < _options.Since) && !(value >= _options.Before);

    internal bool IncludesAddress(string url) => _options.Hosts.Count == 0 || HistoryAddress.Matches(HistoryAddress.Host(url), _options.Hosts);

    internal bool IncludesPage(HistoryPage page) => _options.Hosts.Count == 0 || HistoryAddress.Matches(page.Host, _options.Hosts);

    internal string Address(string url) => BookmarkText.Valid(_options.RemoveQueryStrings ? HistoryAddress.WithoutQuery(url) : url);

    /// <summary>The address of a source page to show. Null, for unknown, when it is on a site the filter leaves out.</summary>
    internal string? Source(string? url) => string.IsNullOrEmpty(url) ? url : IncludesAddress(url!) ? Address(url!) : null;
}

/// <summary>Where visits and downloads come from.</summary>
internal abstract class HistorySource : IDisposable {
    internal abstract IEnumerable<BrowserVisit> Visits(HistoryFilter filter, HistoryFindings findings, CancellationToken cancellationToken);

    internal abstract IEnumerable<BrowserDownload> Downloads(HistoryFilter filter, HistoryFindings findings, CancellationToken cancellationToken);

    public abstract void Dispose();
}

/// <summary>Adds up visits per site and day.</summary>
internal sealed class HistorySummary {
    private readonly TimeZoneInfo _timeZone;
    private readonly Dictionary<string, BrowserSiteVisits> _sites = new(StringComparer.Ordinal);
    private readonly Dictionary<DateTime, (BrowserDailyVisits Day, HashSet<string> Hosts)> _days = new();

    internal HistorySummary(TimeZoneInfo timeZone) => _timeZone = timeZone;

    internal void Add(BrowserVisit visit) {
        if (visit.IsHidden) return;
        string host = visit.Host;
        if (host.Length > 0) {
            if (!_sites.TryGetValue(host, out BrowserSiteVisits? site)) _sites[host] = site = new BrowserSiteVisits(host);
            site.VisitCount++;
            if (visit.Time is { } seen) {
                if (site.FirstVisit == null || seen < site.FirstVisit) site.FirstVisit = seen;
                if (site.LastVisit == null || seen > site.LastVisit) site.LastVisit = seen;
            }
        }
        if (visit.Time is not { } time) return;
        DateTime date = TimeZoneInfo.ConvertTime(time, _timeZone).Date;
        if (!_days.TryGetValue(date, out var day)) _days[date] = day = (new BrowserDailyVisits(date), new HashSet<string>(StringComparer.Ordinal));
        day.Day.VisitCount++;
        if (host.Length > 0 && day.Hosts.Add(host)) day.Day.SiteCount++;
    }

    internal IReadOnlyList<BrowserSiteVisits> TopSites(int count) =>
        _sites.Values.OrderByDescending(static site => site.VisitCount).ThenBy(static site => site.Host, StringComparer.Ordinal).Take(count).ToArray();

    internal IReadOnlyList<BrowserDailyVisits> Days() => _days.Values.Select(static day => day.Day).OrderBy(static day => day.Date).ToArray();
}
