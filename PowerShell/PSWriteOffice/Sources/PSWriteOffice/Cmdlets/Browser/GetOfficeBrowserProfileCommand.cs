using System.Management.Automation;
using OfficeIMO.BrowserData;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Browser;

/// <summary>Lists the browser profiles in a folder you name, or in a backup file.</summary>
/// <para>Name the browser's data folder, one profile folder, or a ZIP file from Backup-OfficeBrowserProfile. With -Browser the
/// command looks in the folder that browser documents for the current user. Nothing else is searched. This command
/// reads only profile names and browser versions; the other browser commands read what they are named after. Account names and email
/// addresses are left out, and passwords, cookies, form data, payment cards, sessions and keys are never opened.</para>
/// <example><summary>List your own Edge profiles.</summary>
/// <code>Get-OfficeBrowserProfile -Browser Edge</code></example>
/// <example><summary>List the Chrome profiles of every user on an old PC's disk.</summary>
/// <code>Get-OfficeBrowserProfile -Path 'E:\Users\*\AppData\Local\Google\Chrome\User Data'</code></example>
/// <example><summary>See what a backup holds.</summary>
/// <code>Get-OfficeBrowserProfile -Path ./old-pc.zip | Select-Object Browser, Name, BookmarkCount, HasHistory</code></example>
[Cmdlet(VerbsCommon.Get, "OfficeBrowserProfile", DefaultParameterSetName = OfficeBrowserSupport.PathSet)]
[OutputType(typeof(BrowserProfile), typeof(BrowserBackupProfile))]
public sealed class GetOfficeBrowserProfileCommand : OfficeBrowserCmdlet {
    /// <summary>Browser data folder, profile folder or backup file, with FileSystem wildcard expansion.</summary>
    [Parameter(Mandatory = true, Position = 0, ValueFromPipeline = true, ParameterSetName = OfficeBrowserSupport.PathSet)]
    [SupportsWildcards, ValidateNotNullOrEmpty]
    public string[] Path { get; set; } = Array.Empty<string>();

    /// <summary>Literal path of a browser data folder, profile folder or backup file. Binds from FullName and PSPath on pipeline input.</summary>
    [Parameter(Mandatory = true, ValueFromPipelineByPropertyName = true, ParameterSetName = OfficeBrowserSupport.LiteralPathSet)]
    [Alias("FullName", "PSPath"), ValidateNotNullOrEmpty]
    public string[] LiteralPath { get; set; } = Array.Empty<string>();

    /// <summary>Browsers whose documented folder of the current user is listed. Safari has one only on macOS.</summary>
    [Parameter(Mandatory = true, ParameterSetName = "Browser"), ValidateNotNullOrEmpty]
    public BrowserKind[] Browser { get; set; } = Array.Empty<BrowserKind>();

    /// <inheritdoc />
    protected override void ProcessRecord() {
        if (ParameterSetName == "Browser") {
            foreach (BrowserKind browser in Browser) {
                ForItem("browser-profile-unreadable", browser, () => List(BrowserProfile.GetDefaultFolder(browser)
                    ?? throw new NotSupportedException(browser + " has no known folder on this operating system.")));
            }
            return;
        }
        bool literal = ParameterSetName == OfficeBrowserSupport.LiteralPathSet;
        foreach (string path in OfficePath.ResolveInputs(this, literal ? LiteralPath : Path, literal, allowDirectory: true))
            ForItem("browser-profile-unreadable", path, () => List(path));
    }

    private void List(string path) {
        if (File.Exists(path)) {
            BrowserBackup backup = BrowserBackup.Load(path, cancellationToken: Token);
            this.WriteFindings(backup.Diagnostics, path);
            WriteObject(backup.Profiles, enumerateCollection: true);
            return;
        }
        IReadOnlyList<BrowserProfile> profiles = BrowserProfile.Find(path, Token);
        if (profiles.Count == 0) WriteWarning("'" + path + "' holds no known browser profile.");
        WriteObject(profiles, enumerateCollection: true);
    }
}
