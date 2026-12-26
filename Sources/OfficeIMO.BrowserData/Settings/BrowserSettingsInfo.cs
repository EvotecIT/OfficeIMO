namespace OfficeIMO.BrowserData;

/// <summary>What a browser opens when it starts.</summary>
public enum BrowserStartup {
    /// <summary>The new tab page. Only Chromium browsers have this choice.</summary>
    NewTab,
    /// <summary>The home page. Only Firefox has this choice.</summary>
    HomePage,
    /// <summary>An empty page. Only Firefox has this choice.</summary>
    BlankPage,
    /// <summary>The windows and tabs of the last time.</summary>
    LastSession,
    /// <summary>The pages in <see cref="BrowserSettingsInfo.StartupPages"/>.</summary>
    Pages,
    /// <summary>The windows and tabs of the last time, and the pages in <see cref="BrowserSettingsInfo.StartupPages"/>.</summary>
    LastSessionAndPages
}

/// <summary>A short, fixed list of a profile's settings.</summary>
/// <remarks>
/// Every property here is null when the profile doesn't store it, or when the stored value is damaged or gives no clear answer. That usually means that the setting is at the browser's
/// default, never changed or, in Firefox, set back to it; the
/// browser's own default isn't guessed. Settings that a company policy or an extension forces aren't stored as the profile's own, so
/// the browser may behave differently. Only these settings are read. Accounts, tokens, site data and everything else in the same files are not.
/// </remarks>
public sealed class BrowserSettingsInfo {
    internal BrowserSettingsInfo(BrowserProfile profile) => (Browser, ProfileName) = (profile.Browser, profile.Name);

    /// <summary>The browser of the profile.</summary>
    public BrowserKind Browser { get; }

    /// <summary>Name of the profile, as in <see cref="BrowserProfile.Name"/>.</summary>
    public string ProfileName { get; }

    /// <summary>
    /// The home page. Firefox can have several. A user name and password in front of the host are removed, and an address in which
    /// their place isn't clear is left out, with a diagnostic. The path, query string and fragment can still hold passwords and access
    /// tokens; <see cref="BrowserSettingsLoadOptions.RemoveQueryStrings"/> removes the query string and the fragment, but not the path.
    /// </summary>
    public IReadOnlyList<string>? HomePages { get; internal set; }

    /// <summary>Whether the home button opens the new tab page instead of <see cref="HomePages"/>. Only Chromium browsers store it.</summary>
    public bool? IsHomePageNewTab { get; internal set; }

    /// <summary>What the browser opens when it starts.</summary>
    public BrowserStartup? Startup { get; internal set; }

    /// <summary>
    /// The pages chosen for the start. Chromium browsers keep them when another choice was made later, so look at <see cref="Startup"/>
    /// too. Firefox opens <see cref="HomePages"/> instead.
    /// </summary>
    public IReadOnlyList<string>? StartupPages { get; internal set; }

    /// <summary>The name of the default search engine. Chromium browsers store it only after a choice, Firefox once it has written its list of engines.</summary>
    public string? SearchEngine { get; internal set; }

    /// <summary>
    /// The folder chosen for downloads, or null for the system's own. The folder isn't opened. It often contains the user's name.
    /// </summary>
    public string? DownloadFolder { get; internal set; }

    /// <summary>Whether the browser asks where to save each download.</summary>
    public bool? AsksWhereToSave { get; internal set; }

    /// <summary>
    /// The language of the browser's own interface, such as <c>pl</c>. Chromium browsers store it for all profiles together, outside the
    /// profile's folder, so it is read only when <see cref="BrowserProfile.Find"/> was given the browser's data folder.
    /// </summary>
    public string? DisplayLanguage { get; internal set; }

    /// <summary>The languages asked for on websites, the preferred one first.</summary>
    public IReadOnlyList<string>? PageLanguages { get; internal set; }

    /// <summary>Whether the browser offers to save passwords. The saved passwords are never read.</summary>
    public bool? SavesPasswords { get; internal set; }

    /// <summary>
    /// Whether the browser saves what is typed into forms: addresses and contact details in Chromium browsers, all form and search
    /// fields in Firefox. The saved entries are never read.
    /// </summary>
    public bool? SavesFormData { get; internal set; }

    /// <summary>
    /// Whether sync is set up. It never says for which account. For Chromium browsers this is true or null, because an account can also
    /// sync without the setting that is read here.
    /// </summary>
    public bool? IsSyncOn { get; internal set; }

    /// <summary>
    /// Whether the warning about dangerous sites and downloads is on: Safe Browsing in Firefox and Chromium browsers. Always null for
    /// Edge, which uses SmartScreen instead.
    /// </summary>
    public bool? IsSafeBrowsingOn { get; internal set; }

    /// <summary>What couldn't be read, such as a setting with a damaged value. It never quotes the content of a file.</summary>
    public IReadOnlyList<OfficeDiagnostic> Diagnostics { get; internal set; } = Array.Empty<OfficeDiagnostic>();
}

/// <summary>What to read from a profile's settings.</summary>
[PowerForge.Fluent.Fluent]
public sealed class BrowserSettingsLoadOptions {
    /// <summary>
    /// Removes the query string and the fragment from the home and startup pages. These often hold private access tokens. A user name and
    /// password are removed in any case. Paths stay, and can hold them too. Defaults to false.
    /// </summary>
    public bool RemoveQueryStrings { get; set; }

    /// <summary>Maximum size of each of the browser's files, also after unpacking. Defaults to 64 MiB.</summary>
    public long MaxInputBytes { get; set; } = 64L * 1024L * 1024L;

    internal BrowserSettingsLoadOptions Snapshot() {
        var copy = (BrowserSettingsLoadOptions)MemberwiseClone();
        ArgumentOutOfRangeException.ThrowIfLessThan(copy.MaxInputBytes, 1);
        return copy;
    }
}
