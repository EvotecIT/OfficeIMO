namespace OfficeIMO.BrowserData;

/// <summary>What to read from a browser's history.</summary>
[PowerForge.Fluent.Fluent]
public sealed class BrowserHistoryLoadOptions {
    /// <summary>Leaves out visits and downloads before this time, and those without a time. Null for no limit.</summary>
    public DateTimeOffset? Since { get; set; }

    /// <summary>Leaves out visits and downloads at or after this time, and those without a time. Null for no limit.</summary>
    public DateTimeOffset? Before { get; set; }

    /// <summary>
    /// Keeps only these sites when not empty. <c>example.com</c> stands for that host and everything below it, such as
    /// <c>www.example.com</c>. A visit or download that came from a page on another site stays, without that page's address.
    /// </summary>
    public IList<string> Hosts { get; private set; } = new List<string>();

    /// <summary>
    /// Removes the query string, the fragment, and a user name and password from every address, also from those of source pages. These often hold search terms
    /// and private access tokens. Paths and page titles stay, and can hold them too. Defaults to false.
    /// </summary>
    public bool RemoveQueryStrings { get; set; }

    /// <summary>Maximum size of the browser's database, together with its log. Defaults to 1 GiB.</summary>
    public long MaxInputBytes { get; set; } = 1024L * 1024L * 1024L;

    /// <summary>An independent copy the caller can go on changing.</summary>
    internal BrowserHistoryLoadOptions Copy() {
        var copy = (BrowserHistoryLoadOptions)MemberwiseClone();
        copy.Hosts = new List<string>(Hosts);
        return copy;
    }

    /// <summary>A checked copy for one run.</summary>
    internal BrowserHistoryLoadOptions Snapshot() {
        BrowserHistoryLoadOptions copy = Copy();
        ArgumentOutOfRangeException.ThrowIfLessThan(copy.MaxInputBytes, 1);
        if (copy.Since >= copy.Before) throw new ArgumentException("Since must be earlier than Before.", nameof(Before));
        copy.Hosts = copy.Hosts.Select(HistoryAddress.FilterHost).ToArray();
        return copy;
    }
}

/// <summary>The files history can be exported to.</summary>
public enum BrowserHistoryFormat {
    /// <summary>A table with one row per entry.</summary>
    Csv,
    /// <summary>A JSON object with one array of entries.</summary>
    Json,
    /// <summary>A page with a table. For visits it starts with the most visited sites and the visits per day.</summary>
    Html
}

/// <summary>Format and shared output settings for exporting history.</summary>
/// <remarks>Dates are written in UTC and no other value depends on a culture, so <see cref="OfficeOutputOptions.Culture"/> and
/// <see cref="OfficeOutputOptions.Progress"/> must stay null.</remarks>
[PowerForge.Fluent.Fluent]
public sealed class BrowserHistorySaveOptions : OfficeOutputOptions {
    /// <summary>The format to write. Null takes it from the file extension, or CSV for a stream.</summary>
    public BrowserHistoryFormat? Format { get; set; }

    /// <summary>The time zone whose days an HTML page counts visits by. Null uses the time zone of this computer.</summary>
    public TimeZoneInfo? TimeZone { get; set; }

    /// <summary>Creates an independent copy.</summary>
    public BrowserHistorySaveOptions Clone() => (BrowserHistorySaveOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new BrowserHistorySaveOptions { Format = Format, TimeZone = TimeZone };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("History");
        if (Progress != null) throw new ArgumentException("A history export reports no progress, so Progress must stay null.", nameof(Progress));
        if (Format is { } format && !OfficeRuntimeCompatibility.IsDefined(format)) throw new ArgumentOutOfRangeException(nameof(Format));
    }

    internal static BrowserHistorySaveOptions Snapshot(BrowserHistorySaveOptions? options) {
        BrowserHistorySaveOptions copy = options?.Clone() ?? new BrowserHistorySaveOptions();
        copy.Validate();
        return copy;
    }
}
