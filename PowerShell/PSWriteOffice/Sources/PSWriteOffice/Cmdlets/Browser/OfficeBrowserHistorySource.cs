using System.Management.Automation;
using System.Threading;
using OfficeIMO.BrowserData;

namespace PSWriteOffice.Cmdlets.Browser;

/// <summary>What Get-OfficeBrowserHistory returns.</summary>
public enum OfficeBrowserHistoryView {
    /// <summary>Every visit.</summary>
    Visits,
    /// <summary>The download list.</summary>
    Downloads,
    /// <summary>The number of visits per site, the most visited first.</summary>
    Sites,
    /// <summary>The number of visits per day.</summary>
    Days
}

/// <summary>The filters and sources the history commands share.</summary>
internal static class OfficeBrowserHistorySource {
    internal static BrowserHistory Open(BrowserProfile? profile, BrowserBackupProfile? backup, DateTimeOffset? since, DateTimeOffset? before,
        string[] hosts, bool removeQueryStrings, CancellationToken cancellationToken) {
        var options = new BrowserHistoryLoadOptions { Since = since, Before = before, RemoveQueryStrings = removeQueryStrings };
        foreach (string host in hosts) options.Hosts.Add(host);
        return profile != null ? profile.LoadHistory(options, cancellationToken) : backup!.LoadHistory(options);
    }
}
