namespace OfficeIMO.BrowserData;

/// <summary>How a page was opened.</summary>
public enum BrowserVisitType {
    /// <summary>The browser doesn't say. Safari never does.</summary>
    Unknown,
    /// <summary>A link on another page.</summary>
    Link,
    /// <summary>An address typed or picked in the address bar.</summary>
    Typed,
    /// <summary>A bookmark, or another suggestion of the browser's own pages.</summary>
    Bookmark,
    /// <summary>A search from the address bar.</summary>
    Search,
    /// <summary>A form sent on another page.</summary>
    FormSubmit,
    /// <summary>A start page, or an address another program opened.</summary>
    StartPage,
    /// <summary>The same page loaded again, or restored with its tab.</summary>
    Reload,
    /// <summary>A redirect from another address.</summary>
    Redirect,
    /// <summary>A download.</summary>
    Download,
    /// <summary>Content inside another page, such as a frame.</summary>
    Embedded
}

/// <summary>One visit to a page.</summary>
public sealed class BrowserVisit {
    private readonly HistoryPage? _page;

    internal BrowserVisit(string url, HistoryPage? page = null) => (Url, _page) = (url, page);

    /// <summary>The address as text. It is never opened.</summary>
    public string Url { get; }

    /// <summary>The page's title, or an empty text when it has none.</summary>
    public string Title { get; internal set; } = string.Empty;

    /// <summary>When the page was opened, or null when the browser stored no valid time.</summary>
    public DateTimeOffset? Time { get; internal set; }

    /// <summary>How the page was opened.</summary>
    public BrowserVisitType Type { get; internal set; }

    /// <summary>
    /// The address of the page this visit came from. An empty text when the browser stored that there was none, as for a typed
    /// address, and null when it is unknown.
    /// </summary>
    /// <remarks>
    /// After a redirect it is the address that redirected, whose own visit has <see cref="IsHidden"/> and its own source. Safari
    /// stores a source only for redirects. A source on a site that <see cref="BrowserHistoryLoadOptions.Hosts"/> leaves out is null.
    /// </remarks>
    public string? SourceUrl { get; internal set; }

    /// <summary>
    /// Whether the address was typed or picked in the address bar, or null when unknown. Safari never says.
    /// </summary>
    /// <remarks>
    /// A search from the address bar doesn't count, because its address wasn't typed. Going back to a typed page doesn't count
    /// either, although <see cref="Type"/> keeps saying <see cref="BrowserVisitType.Typed"/> for it. When a typed address redirects,
    /// Chromium browsers count both addresses and Firefox only the first.
    /// </remarks>
    public bool? IsTyped { get; internal set; }

    /// <summary>How often the browser counts the page as visited.</summary>
    public long VisitCount { get; internal set; }

    /// <summary>How long the page was open, or null when unknown. Only Chromium browsers store it.</summary>
    public TimeSpan? Duration { get; internal set; }

    /// <summary>
    /// Whether the visit came from another device through sync. Null for Firefox, which doesn't store it.
    /// </summary>
    public bool? IsSynced { get; internal set; }

    /// <summary>
    /// Whether the visit is one the browser leaves out of its own history page: an address that only redirected to another
    /// one, or content inside a page. The reports leave them out too.
    /// </summary>
    public bool IsHidden { get; internal set; }

    /// <summary>The host of the address. Visits to one page share it.</summary>
    internal string Host => _page?.Host ?? HistoryAddress.Host(Url);
}

/// <summary>How a download ended.</summary>
public enum BrowserDownloadState {
    /// <summary>The browser doesn't say.</summary>
    Unknown,
    /// <summary>The file was still being loaded.</summary>
    InProgress,
    /// <summary>The file is complete.</summary>
    Complete,
    /// <summary>The user stopped it.</summary>
    Canceled,
    /// <summary>It failed or was interrupted.</summary>
    Failed,
    /// <summary>The browser or a policy blocked it.</summary>
    Blocked
}

/// <summary>One entry of the browser's download list. The file itself is never looked at.</summary>
public sealed class BrowserDownload {
    internal BrowserDownload(string url, string path) => (Url, Path) = (url, path);

    /// <summary>The address the file came from, as text. After redirects it is the last one.</summary>
    public string Url { get; }

    /// <summary>
    /// The address of the page the download was started from. An empty text when the browser stored that there was none, and null
    /// when it is unknown. Safari doesn't store it.
    /// </summary>
    /// <remarks>
    /// Chromium browsers name the page in the tab, or else the referring address, which can be shortened to its site. A source on a
    /// site that <see cref="BrowserHistoryLoadOptions.Hosts"/> leaves out is null.
    /// </remarks>
    public string? SourceUrl { get; internal set; }

    /// <summary>
    /// The type of content the server or the browser gave the file, such as <c>application/pdf</c>, or null when unknown. Only
    /// Chromium browsers store it.
    /// </summary>
    public string? MimeType { get; internal set; }

    /// <summary>Where the file was saved, or an empty text when the browser doesn't say.</summary>
    public string Path { get; }

    /// <summary>The file's name.</summary>
    public string FileName => Path.Substring(Path.LastIndexOfAny(new[] { '/', '\\' }) + 1);

    /// <summary>When the download started, or null when unknown.</summary>
    public DateTimeOffset? Started { get; internal set; }

    /// <summary>When it ended, or null when unknown.</summary>
    public DateTimeOffset? Ended { get; internal set; }

    /// <summary>Number of bytes received, or null when unknown.</summary>
    public long? ReceivedBytes { get; internal set; }

    /// <summary>Size of the whole file, or null when unknown.</summary>
    public long? TotalBytes { get; internal set; }

    /// <summary>How the download ended.</summary>
    public BrowserDownloadState State { get; internal set; }
}

/// <summary>The visits to one site.</summary>
public sealed class BrowserSiteVisits {
    internal BrowserSiteVisits(string host) => Host = host;

    /// <summary>The site's host name in lowercase.</summary>
    public string Host { get; }

    /// <summary>Number of visits.</summary>
    public long VisitCount { get; internal set; }

    /// <summary>The first visit, or null when no visit has a valid time.</summary>
    public DateTimeOffset? FirstVisit { get; internal set; }

    /// <summary>The last visit, or null when no visit has a valid time.</summary>
    public DateTimeOffset? LastVisit { get; internal set; }
}

/// <summary>The visits of one day.</summary>
public sealed class BrowserDailyVisits {
    internal BrowserDailyVisits(DateTime date) => Date = date;

    /// <summary>The day, at midnight.</summary>
    public DateTime Date { get; }

    /// <summary>Number of visits.</summary>
    public long VisitCount { get; internal set; }

    /// <summary>Number of different sites.</summary>
    public int SiteCount { get; internal set; }
}
