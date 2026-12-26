using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.BrowserData;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Browser;

/// <summary>Reads bookmarks from a bookmark file, a browser profile or a backup.</summary>
/// <para>Reads the HTML file every browser exports, the Bookmarks file of Chromium browsers, Firefox backups and Safari property lists.
/// The result is one set of bookmarks per source, with the top folders Toolbar, Menu, Other, Mobile and ReadingList. GetBookmarks()
/// lists all bookmarks with their folder. Edit the set with AddBookmark, AddFolder and Remove of a folder and with the properties of
/// a bookmark, then pass it to Export-OfficeBrowserBookmark or Restore-OfficeBrowserBookmark. The source isn't changed. What couldn't
/// be read is written as warnings.</para>
/// <example><summary>List the bookmarks of a file with their folders.</summary>
/// <code>(Get-OfficeBrowserBookmark -Path ./bookmarks.html).GetBookmarks() | Select-Object FolderPath, Title, Url</code></example>
/// <example><summary>Export the bookmarks of your Edge profile to HTML.</summary>
/// <code>Get-OfficeBrowserProfile -Browser Edge | Where-Object IsDefault | Get-OfficeBrowserBookmark |
///     Export-OfficeBrowserBookmark -Path ./bookmarks.html</code></example>
/// <example><summary>Add a bookmark, change an address and remove a bookmark.</summary>
/// <code>$bookmarks = Get-OfficeBrowserBookmark -Path ./bookmarks.html
/// $null = $bookmarks.Toolbar.AddFolder('Work').AddBookmark('Intranet', 'https://intranet.example.com/')
/// $bookmarks.GetBookmarks() | Where-Object Url -eq 'http://wiki.example.com/' | ForEach-Object { $_.Url = 'https://wiki.example.com/' }
/// $bookmarks.GetBookmarks() | Where-Object Url -like '*old.example.com*' | ForEach-Object { $null = $_.Parent.Remove($_) }
/// $bookmarks | Export-OfficeBrowserBookmark -Path ./bookmarks.html</code></example>
[Cmdlet(VerbsCommon.Get, "OfficeBrowserBookmark", DefaultParameterSetName = OfficeBrowserSupport.PathSet)]
[OutputType(typeof(BrowserBookmarks))]
public sealed class GetOfficeBrowserBookmarkCommand : OfficeBrowserCmdlet {
    /// <summary>Bookmark file, with FileSystem wildcard expansion.</summary>
    [Parameter(Mandatory = true, Position = 0, ValueFromPipeline = true, ParameterSetName = OfficeBrowserSupport.PathSet)]
    [SupportsWildcards, ValidateNotNullOrEmpty]
    public string[] Path { get; set; } = Array.Empty<string>();

    /// <summary>Literal path of a bookmark file. Binds from FullName and PSPath on pipeline input.</summary>
    [Parameter(Mandatory = true, ValueFromPipelineByPropertyName = true, ParameterSetName = OfficeBrowserSupport.LiteralPathSet)]
    [Alias("FullName", "PSPath"), ValidateNotNullOrEmpty]
    public string[] LiteralPath { get; set; } = Array.Empty<string>();

    /// <summary>Profile from Get-OfficeBrowserProfile. The browser may be running. While Firefox runs on Windows, its newest automatic backup is read and a warning gives its date.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = OfficeBrowserSupport.ProfileSet), ValidateNotNull]
    public BrowserProfile Profile { get; set; } = null!;

    /// <summary>Profile in a backup file, from Get-OfficeBrowserProfile.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = OfficeBrowserSupport.BackupProfileSet), ValidateNotNull]
    public BrowserBackupProfile BackupProfile { get; set; } = null!;

    /// <summary>Limits, and the encoding or format of a file, as BrowserBookmarksLoadOptions or a hashtable of its properties.</summary>
    [Parameter, OfficeOptionsTransformation(typeof(BrowserBookmarksLoadOptions))]
    public BrowserBookmarksLoadOptions? LoadOptions { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        switch (ParameterSetName) {
            case OfficeBrowserSupport.ProfileSet:
                Read(OfficeBrowserSupport.Label(Profile.Browser, Profile.Name), Profile, options => Profile.LoadBookmarks(options, Token));
                break;
            case OfficeBrowserSupport.BackupProfileSet:
                Read(OfficeBrowserSupport.Label(BackupProfile.Browser, BackupProfile.Name), BackupProfile, options => BackupProfile.LoadBookmarks(options, Token));
                break;
            default:
                bool literal = ParameterSetName == OfficeBrowserSupport.LiteralPathSet;
                foreach (string path in OfficePath.ResolveInputs(this, literal ? LiteralPath : Path, literal))
                    Read(path, path, options => BrowserBookmarks.Load(path, options, Token));
                break;
        }
    }

    private void Read(string label, object input, Func<BrowserBookmarksLoadOptions, BrowserBookmarks> load) => ForItem("browser-bookmarks-unreadable", input, () => {
        BrowserBookmarksLoadOptions options = LoadOptions ?? new BrowserBookmarksLoadOptions();
        // The caller's options object is restored after the call.
        Action<OfficeConversionReport>? callback = options.OnReport;
        OfficeConversionReport? report = null;
        BrowserBookmarks bookmarks;
        options.OnReport = value => { report = value; callback?.Invoke(value); };
        try { bookmarks = load(options); }
        finally { options.OnReport = callback; }
        if (report != null) this.WriteFindings(report.Diagnostics, label);
        WriteObject(bookmarks);
    });
}
