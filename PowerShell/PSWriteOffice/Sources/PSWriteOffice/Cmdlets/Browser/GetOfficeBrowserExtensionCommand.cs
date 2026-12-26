using System.Management.Automation;
using OfficeIMO.BrowserData;

namespace PSWriteOffice.Cmdlets.Browser;

/// <summary>Lists the extensions and themes of a browser profile.</summary>
/// <para>Every item has its name, version, source, state, permissions and the sites it may read and change. The browser's own parts
/// are in the list too, with the source BuiltIn. Only the browser's list and the extensions' manifests and translations are read,
/// never what an extension stored. The browser may keep running. Safari's extensions can't be listed.</para>
/// <example><summary>List what the user or somebody else added to Edge.</summary>
/// <code>Get-OfficeBrowserProfile -Browser Edge | Get-OfficeBrowserExtension | Where-Object Source -ne BuiltIn</code></example>
/// <example><summary>Find extensions that are on, can read every website and didn't come from a store or a policy.</summary>
/// <code>Get-OfficeBrowserProfile -Path 'E:\Users\*\AppData\Local\Google\Chrome\User Data' | Get-OfficeBrowserExtension |
///     Where-Object { $_.IsEnabled -and $_.CanAccessAllSites -and $_.Source -notin 'BuiltIn', 'Store', 'Policy' }</code></example>
/// <example><summary>Save the store pages to install the same extensions on another PC.</summary>
/// <code>Get-OfficeBrowserProfile -Browser Chrome | Get-OfficeBrowserExtension | Where-Object StoreUrl |
///     Select-Object ProfileName, Name, StoreUrl | Export-Csv ./extensions.csv</code></example>
[Cmdlet(VerbsCommon.Get, "OfficeBrowserExtension")]
[OutputType(typeof(BrowserExtensionInfo))]
public sealed class GetOfficeBrowserExtensionCommand : OfficeBrowserCmdlet {
    /// <summary>Profile from Get-OfficeBrowserProfile.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true), ValidateNotNull]
    public BrowserProfile Profile { get; set; } = null!;

    /// <inheritdoc />
    protected override void ProcessRecord() => ForItem("browser-extensions-unreadable", Profile, () => {
        BrowserExtensionsResult result = Profile.LoadExtensions(cancellationToken: Token);
        WriteObject(result.Extensions, enumerateCollection: true);
        this.WriteFindings(result.Diagnostics, OfficeBrowserSupport.Label(Profile.Browser, Profile.Name));
    });
}
