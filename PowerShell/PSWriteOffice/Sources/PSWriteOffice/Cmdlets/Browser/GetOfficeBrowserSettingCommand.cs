using System.Management.Automation;
using OfficeIMO.BrowserData;

namespace PSWriteOffice.Cmdlets.Browser;

/// <summary>Reads a short, fixed list of settings of a browser profile.</summary>
/// <para>The list has the home page, what opens at the start, the search engine, the download folder, the languages, and whether
/// saving passwords and forms, sync and Safe Browsing are on. An empty value means that the setting isn't stored or isn't clear,
/// usually because it is at its default. What a company policy or an extension forces isn't in the profile, so the browser may behave
/// differently. Accounts, saved passwords and everything else are never read. The browser may keep running. Safari's settings can't be read.</para>
/// <example><summary>Show the settings of every Edge profile.</summary>
/// <code>Get-OfficeBrowserProfile -Browser Edge | Get-OfficeBrowserSetting -RemoveQueryStrings</code></example>
/// <example><summary>Find Chrome profiles in which Safe Browsing was turned off.</summary>
/// <code>Get-OfficeBrowserProfile -Path 'E:\Users\*\AppData\Local\Google\Chrome\User Data' | Get-OfficeBrowserSetting |
///     Where-Object IsSafeBrowsingOn -eq $false</code></example>
[Cmdlet(VerbsCommon.Get, "OfficeBrowserSetting")]
[OutputType(typeof(BrowserSettingsInfo))]
public sealed class GetOfficeBrowserSettingCommand : OfficeBrowserCmdlet {
    /// <summary>Profile from Get-OfficeBrowserProfile.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true), ValidateNotNull]
    public BrowserProfile Profile { get; set; } = null!;

    /// <summary>Remove the query string and the fragment from the home and startup pages. A user name and password in front of the host are always removed. Paths stay, and can still hold passwords and tokens.</summary>
    [Parameter]
    public SwitchParameter RemoveQueryStrings { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() => ForItem("browser-settings-unreadable", Profile, () => {
        BrowserSettingsInfo settings = Profile.LoadSettings(new BrowserSettingsLoadOptions { RemoveQueryStrings = RemoveQueryStrings }, Token);
        WriteObject(settings);
        this.WriteFindings(settings.Diagnostics, OfficeBrowserSupport.Label(Profile.Browser, Profile.Name));
    });
}
