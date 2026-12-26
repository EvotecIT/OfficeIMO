using System.Management.Automation;
using OfficeIMO.BrowserData;

namespace PSWriteOffice.Cmdlets.Browser;

/// <summary>Reads visited pages, downloads, or visits per site or day from a browser profile or a backup.</summary>
/// <para>History is private. Get the consent of the person it belongs to. Addresses can hold search terms and links that sign their
/// owner in. -RemoveQueryStrings removes the query string, the fragment, and a user name and password. Paths and page titles stay,
/// so terms and tokens in them remain. The profile isn't changed and Chromium browsers may keep running. Firefox on
/// Windows must be closed. The command works on a temporary copy that only you can read, and deletes it. History can't be put back
/// into a browser.</para>
/// <example><summary>List the downloads of a profile.</summary>
/// <code>Get-OfficeBrowserProfile -Browser Edge | Where-Object IsDefault | Get-OfficeBrowserHistory -View Downloads</code></example>
/// <example><summary>Count last month's visits to one company's sites.</summary>
/// <code>Get-OfficeBrowserProfile -Path ./old-pc.zip |
///     Get-OfficeBrowserHistory -View Sites -Since (Get-Date).AddDays(-30) -HostName example.com -RemoveQueryStrings</code></example>
[Cmdlet(VerbsCommon.Get, "OfficeBrowserHistory", DefaultParameterSetName = OfficeBrowserSupport.ProfileSet)]
[OutputType(typeof(BrowserVisit), typeof(BrowserDownload), typeof(BrowserSiteVisits), typeof(BrowserDailyVisits))]
public sealed class GetOfficeBrowserHistoryCommand : OfficeBrowserCmdlet {
    /// <summary>Profile from Get-OfficeBrowserProfile.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = OfficeBrowserSupport.ProfileSet), ValidateNotNull]
    public BrowserProfile? Profile { get; set; }

    /// <summary>Profile in a backup file that was made with -IncludeHistory.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = OfficeBrowserSupport.BackupProfileSet), ValidateNotNull]
    public BrowserBackupProfile? BackupProfile { get; set; }

    /// <summary>Visits (the default), Downloads, Sites or Days. Sites and Days leave out redirects and frames, and Days uses the time zone of this computer.</summary>
    [Parameter]
    public OfficeBrowserHistoryView View { get; set; } = OfficeBrowserHistoryView.Visits;

    /// <summary>Leave out entries before this time.</summary>
    [Parameter]
    public DateTimeOffset? Since { get; set; }

    /// <summary>Leave out entries at or after this time.</summary>
    [Parameter]
    public DateTimeOffset? Before { get; set; }

    /// <summary>Keep only these sites. example.com also stands for www.example.com and everything else below it.</summary>
    [Parameter, ValidateNotNullOrEmpty]
    public string[] HostName { get; set; } = Array.Empty<string>();

    /// <summary>Remove the query string, the fragment, and a user name and password from every address. Paths and page titles stay, and can still hold search terms and tokens.</summary>
    [Parameter]
    public SwitchParameter RemoveQueryStrings { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        bool isProfile = ParameterSetName == OfficeBrowserSupport.ProfileSet;
        string label = isProfile ? OfficeBrowserSupport.Label(Profile!.Browser, Profile.Name) : OfficeBrowserSupport.Label(BackupProfile!.Browser, BackupProfile.Name);
        ForItem("browser-history-unreadable", isProfile ? Profile! : BackupProfile!, () => {
            using BrowserHistory history = OfficeBrowserHistorySource.Open(isProfile ? Profile : null, BackupProfile, Since, Before, HostName, RemoveQueryStrings, Token);
            IEnumerable<object> items = View switch {
                OfficeBrowserHistoryView.Downloads => history.GetDownloads(Token),
                OfficeBrowserHistoryView.Sites => history.GetTopSites(int.MaxValue, Token),
                OfficeBrowserHistoryView.Days => history.GetDailyVisits(cancellationToken: Token),
                _ => history.GetVisits(Token)
            };
            foreach (object item in items) WriteObject(item);
            this.WriteFindings(history.Diagnostics, label);
        });
    }
}
