using System.Management.Automation;
using System.Threading;
using OfficeIMO;
using OfficeIMO.BrowserData;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Browser;

/// <summary>Writes the visited pages or the download list of a browser profile or a backup to a CSV, JSON or HTML file.</summary>
/// <para>The file extension picks the format. An HTML file starts with the most visited sites and the visits per day. The file isn't
/// encrypted and shows what its owner looked at, so get their consent. -RemoveQueryStrings removes the query string,
/// the fragment, and a user name and password from every address. Paths and page titles stay, and can still hold search terms and
/// links that sign their owner in.</para>
/// <example><summary>Write the history of the default Edge profile to HTML.</summary>
/// <code>Get-OfficeBrowserProfile -Browser Edge | Where-Object IsDefault | Export-OfficeBrowserHistory -Path ./history.html -RemoveQueryStrings</code></example>
/// <example><summary>Write the downloads of one week from a backup to CSV.</summary>
/// <code>Get-OfficeBrowserProfile -Path ./old-pc.zip | Where-Object Name -eq 'Work' |
///     Export-OfficeBrowserHistory -Path ./downloads.csv -Downloads -Since 2026-12-01 -Before 2026-12-08</code></example>
[Cmdlet(VerbsData.Export, "OfficeBrowserHistory", SupportsShouldProcess = true, DefaultParameterSetName = OfficeBrowserSupport.ProfileSet)]
[OutputType(typeof(FileInfo))]
public sealed class ExportOfficeBrowserHistoryCommand : OfficeSaveCmdlet, IDisposable {
    private readonly CancellationTokenSource _stop = new();
    private readonly List<(BrowserProfile? Profile, BrowserBackupProfile? Backup)> _sources = new();

    /// <summary>Profile from Get-OfficeBrowserProfile. One file takes the history of one profile.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = OfficeBrowserSupport.ProfileSet), ValidateNotNull]
    public BrowserProfile? Profile { get; set; }

    /// <summary>Profile in a backup file that was made with -IncludeHistory.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = OfficeBrowserSupport.BackupProfileSet), ValidateNotNull]
    public BrowserBackupProfile? BackupProfile { get; set; }

    /// <summary>The file to write: .csv, .json or .html.</summary>
    [Parameter(Mandatory = true, Position = 0), ValidateNotNullOrEmpty]
    public string Path { get; set; } = string.Empty;

    /// <summary>Write the download list instead of the visits.</summary>
    [Parameter]
    public SwitchParameter Downloads { get; set; }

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

    /// <summary>Refuse the export when an entry can't be written complete, before a file is written.</summary>
    [Parameter]
    public SwitchParameter FailOnLoss { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() =>
        _sources.Add(ParameterSetName == OfficeBrowserSupport.ProfileSet ? (Profile, null) : (null, BackupProfile));

    /// <inheritdoc />
    protected override void EndProcessing() {
        if (_sources.Count == 0) return;
        if (_sources.Count > 1)
            InvalidArgument(new ArgumentException("One file takes the history of one profile, and " + _sources.Count + " were given. Export them one at a time."), Path);
        string destination = ResolveOutputPath(Path);
        SaveDocument(destination, Downloads ? "Export browser downloads" : "Export browser history", () => {
            using BrowserHistory history = OfficeBrowserHistorySource.Open(_sources[0].Profile, _sources[0].Backup, Since, Before, HostName, RemoveQueryStrings, _stop.Token);
            var options = new BrowserHistorySaveOptions {
                LossPolicy = FailOnLoss ? OfficeLossPolicy.Fail : OfficeLossPolicy.Report,
                FileConflict = NoClobber ? OfficeFileConflictPolicy.Fail : OfficeFileConflictPolicy.Replace
            };
            return Downloads ? history.SaveDownloads(destination, options, _stop.Token) : history.SaveVisits(destination, options, _stop.Token);
        });
    }

    /// <inheritdoc />
    protected override void StopProcessing() => _stop.Cancel();

    /// <summary>Releases the cancellation source.</summary>
    public void Dispose() => _stop.Dispose();
}
