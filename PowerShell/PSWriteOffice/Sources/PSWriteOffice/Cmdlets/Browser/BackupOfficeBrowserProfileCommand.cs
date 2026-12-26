using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.BrowserData;

namespace PSWriteOffice.Cmdlets.Browser;

/// <summary>Backs up the bookmarks, and on request the history, of browser profiles to one ZIP file.</summary>
/// <para>The browsers may be running. The finished file is opened and checked before the command returns. A profile that can't be read
/// is left out and named in a warning. The backup isn't encrypted and shows which sites its owner uses, so keep it where only they can
/// read it. It never holds passwords, cookies, form data, payment cards, sessions, keys, settings or extensions.</para>
/// <para>Read the backup with Get-OfficeBrowserProfile -Path, and put its bookmarks into a browser with Restore-OfficeBrowserBookmark.
/// History can be read and exported from a backup, but not put back.</para>
/// <example><summary>Back up all your Edge and Chrome profiles.</summary>
/// <code>Get-OfficeBrowserProfile -Browser Edge, Chrome | Backup-OfficeBrowserProfile -Path ./old-pc.zip</code></example>
/// <example><summary>Include the history, with query strings removed from its addresses.</summary>
/// <code>$backup = Get-OfficeBrowserProfile -Browser Edge | Backup-OfficeBrowserProfile -Path ./old-pc.zip -IncludeHistory -RemoveQueryStrings
/// $backup.Diagnostics</code></example>
[Cmdlet(VerbsData.Backup, "OfficeBrowserProfile", SupportsShouldProcess = true, DefaultParameterSetName = "Bookmarks")]
[OutputType(typeof(BrowserBackup))]
public sealed class BackupOfficeBrowserProfileCommand : OfficeBrowserCmdlet {
    private readonly List<BrowserProfile> _profiles = new();

    /// <summary>Profiles from Get-OfficeBrowserProfile. All of them go into the same file.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true), ValidateNotNullOrEmpty]
    public BrowserProfile[] Profile { get; set; } = Array.Empty<BrowserProfile>();

    /// <summary>The ZIP file to write.</summary>
    [Parameter(Mandatory = true, Position = 0), ValidateNotNullOrEmpty]
    public string Path { get; set; } = string.Empty;

    /// <summary>Also back up visited pages and the download list.</summary>
    [Parameter(Mandatory = true, ParameterSetName = "History")]
    public SwitchParameter IncludeHistory { get; set; }

    /// <summary>Remove the query string, the fragment, and a user name and password from every address in the history. Paths and page titles stay, and can still hold search terms and tokens.</summary>
    [Parameter(ParameterSetName = "History")]
    public SwitchParameter RemoveQueryStrings { get; set; }

    /// <summary>Leave out the browsers' own bookmark files. The backup then lacks the fields only that browser knows.</summary>
    [Parameter]
    public SwitchParameter NoOriginalFiles { get; set; }

    /// <summary>Refuse the backup when a profile can't be read or saved complete.</summary>
    [Parameter]
    public SwitchParameter FailOnLoss { get; set; }

    /// <summary>Refuse to replace an existing file.</summary>
    [Parameter]
    public SwitchParameter NoClobber { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() => _profiles.AddRange(Profile);

    /// <inheritdoc />
    protected override void EndProcessing() {
        if (_profiles.Count == 0) return;
        ForItem("browser-backup-failed", Path, () => {
            string destination = ResolveOutputPath(Path);
            if (!ShouldProcess(destination, "Back up " + _profiles.Count + (_profiles.Count == 1 ? " browser profile" : " browser profiles"))) return;
            BrowserBackup backup = BrowserBackup.Create(_profiles, destination, new BrowserBackupOptions {
                IncludeOriginalFiles = !NoOriginalFiles,
                History = IncludeHistory ? new BrowserHistoryLoadOptions { RemoveQueryStrings = RemoveQueryStrings } : null,
                LossPolicy = FailOnLoss ? OfficeLossPolicy.Fail : OfficeLossPolicy.Report,
                FileConflict = NoClobber ? OfficeFileConflictPolicy.Fail : OfficeFileConflictPolicy.Replace
            }, Token);
            this.WriteFindings(backup.Diagnostics);
            WriteObject(backup);
        });
    }
}
