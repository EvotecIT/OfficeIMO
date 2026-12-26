namespace OfficeIMO.BrowserData;

/// <summary>What kind of add-on an entry in a browser's list is.</summary>
public enum BrowserExtensionKind {
    /// <summary>The browser stores a kind this library doesn't know, or none.</summary>
    Unknown,
    /// <summary>An extension.</summary>
    Extension,
    /// <summary>A theme, which only changes colors and pictures.</summary>
    Theme,
    /// <summary>A packaged or hosted app of an older Chromium browser.</summary>
    App,
    /// <summary>A translation of the browser's own interface. Only Firefox has these.</summary>
    LanguagePack,
    /// <summary>A spelling dictionary. Only Firefox has these.</summary>
    Dictionary
}

/// <summary>Where an extension came from.</summary>
public enum BrowserExtensionSource {
    /// <summary>The profile doesn't say, as for a file the user opened, a site other than the store, or Opera's own store.</summary>
    Unknown,
    /// <summary>The Chrome Web Store, Microsoft Edge Add-ons or addons.mozilla.org.</summary>
    Store,
    /// <summary>A policy of the company or administrator.</summary>
    Policy,
    /// <summary>Another program or the maker of the PC, through the registry or a file outside the profile.</summary>
    OtherProgram,
    /// <summary>A folder on this computer that a developer loaded. Firefox forgets these when it closes, so it never lists one.</summary>
    Unpacked,
    /// <summary>A part of the browser itself. Browsers don't show most of these.</summary>
    BuiltIn
}

/// <summary>Why an extension is turned off.</summary>
public enum BrowserExtensionDisabledReason {
    /// <summary>A reason this library doesn't know, or the browser stored none.</summary>
    Other,
    /// <summary>The user turned it off.</summary>
    User,
    /// <summary>An update asks for more permissions and the user hasn't agreed yet.</summary>
    MorePermissions,
    /// <summary>A policy of the company or administrator.</summary>
    Policy,
    /// <summary>The browser's maker lists it as malware, vulnerable, unwanted or against the store's rules.</summary>
    Blocked,
    /// <summary>The browser couldn't confirm that it comes from the store or that its signature is valid.</summary>
    NotVerified,
    /// <summary>Its files were changed or damaged.</summary>
    Damaged,
    /// <summary>It doesn't work with this browser version or computer.</summary>
    Incompatible,
    /// <summary>It uses a manifest version the browser no longer supports.</summary>
    UnsupportedManifestVersion,
    /// <summary>It was added by another program, another device or a child's account and waits for a confirmation.</summary>
    AwaitingApproval,
    /// <summary>It is loaded from a folder, and the browser's developer mode is off.</summary>
    DeveloperModeOff,
    /// <summary>Another extension turned it off.</summary>
    AnotherExtension
}

/// <summary>One extension or theme a browser profile lists.</summary>
/// <remarks>
/// The browser's own list and the extension's manifest and translations are the only source. Nothing an extension stored is read.
/// Names and descriptions are the extension's own words, without control and other invisible characters.
/// </remarks>
public sealed class BrowserExtensionInfo {
    internal BrowserExtensionInfo(BrowserProfile profile, string id) => (Browser, ProfileName, Id) = (profile.Browser, profile.Name, id);

    /// <summary>The browser of the profile.</summary>
    public BrowserKind Browser { get; }

    /// <summary>Name of the profile, as in <see cref="BrowserProfile.Name"/>.</summary>
    public string ProfileName { get; }

    /// <summary>The extension's id. The same extension has another id in each store.</summary>
    public string Id { get; }

    /// <summary>
    /// The name, or null when the profile doesn't have it, as for an extension loaded from a folder. Chromium browsers store it in the
    /// language they last showed; for Firefox it is in the extension's default language.
    /// </summary>
    public string? Name { get; internal set; }

    /// <summary>The description, or null when there is none.</summary>
    public string? Description { get; internal set; }

    /// <summary>The version, or null when the profile doesn't have it.</summary>
    public string? Version { get; internal set; }

    /// <summary>Whether it is an extension, a theme or something else.</summary>
    public BrowserExtensionKind Kind { get; internal set; }

    /// <summary>Where it came from.</summary>
    public BrowserExtensionSource Source { get; internal set; }

    /// <summary>
    /// Its page in the store, or null unless the browser stored that it came from there. The page may be gone since. The address is made
    /// from the id; it isn't opened.
    /// </summary>
    public string? StoreUrl { get; internal set; }

    /// <summary>
    /// The folder of an extension with <see cref="BrowserExtensionSource.Unpacked"/>, as the browser stored it, or null for others.
    /// The folder isn't read. It often contains the user's name.
    /// </summary>
    public string? UnpackedFolder { get; internal set; }

    /// <summary>
    /// Whether the extension is turned on. Null when a value that decides it is damaged or unknown to this library, unless another one
    /// says that the extension is off.
    /// </summary>
    public bool? IsEnabled { get; internal set; } = true;

    /// <summary>Why the extension is turned off. Empty when it is on or when that is unknown.</summary>
    public IReadOnlyList<BrowserExtensionDisabledReason> DisabledReasons { get; internal set; } = Array.Empty<BrowserExtensionDisabledReason>();

    /// <summary>
    /// The browser functions it may use, such as <c>cookies</c> or <c>tabs</c>, by their names in the manifest. Null when the profile
    /// doesn't say. For Firefox, those granted later while the extension ran are missing.
    /// </summary>
    public IReadOnlyList<string>? Permissions { get; internal set; }

    /// <summary>
    /// The sites whose pages it may read and change, as patterns such as <c>https://*.example.com/*</c> or <c>&lt;all_urls&gt;</c>. Null
    /// when the profile doesn't say. When the user limited the access in a Chromium browser, these are the sites that are left. A
    /// diagnostic says when a part couldn't be read and more sites may be allowed. For
    /// Firefox they are those the extension asks for, because the user's own choice isn't in the file that is read.
    /// </summary>
    public IReadOnlyList<string>? Sites { get; internal set; }

    /// <summary>
    /// Whether <see cref="Sites"/> has a pattern for every website. One for only http or https counts too. Null when the sites are unknown,
    /// when some of them couldn't be read, or when a pattern covers only certain pages of every website.
    /// </summary>
    public bool? CanAccessAllSites => Sites == null ? null
        : Sites.Any(static site => site is "<all_urls>" or "*://*/*" or "http://*/*" or "https://*/*") ? true
        : !AreSitesComplete || Sites.Any(static site => SitePattern.TryParse(site, out SitePattern pattern) && pattern.IsForEveryHost) ? null : false;

    /// <summary>Whether <see cref="Sites"/> has every pattern the profile stores.</summary>
    internal bool AreSitesComplete { get; set; } = true;

    /// <summary>
    /// Whether the user limited the site access, for example to a click on the extension. Null when the profile doesn't say, as for Firefox.
    /// </summary>
    public bool? IsSiteAccessLimited { get; internal set; }

    /// <summary>The version of the manifest format, 2 or 3 in current browsers, or null when unknown.</summary>
    public int? ManifestVersion { get; internal set; }

    /// <summary>When it was first installed in this profile, or null when unknown. Older Chromium browsers store only <see cref="Updated"/>.</summary>
    public DateTimeOffset? Installed { get; internal set; }

    /// <summary>When it was last updated, which is the time of the installation until the first update, or null when unknown.</summary>
    public DateTimeOffset? Updated { get; internal set; }
}

/// <summary>The extensions a browser profile lists, with what couldn't be read.</summary>
public sealed class BrowserExtensionsResult {
    internal BrowserExtensionsResult(IReadOnlyList<BrowserExtensionInfo> extensions, IReadOnlyList<OfficeDiagnostic> diagnostics) =>
        (Extensions, Diagnostics) = (extensions, diagnostics);

    /// <summary>
    /// The extensions by name, those without a name last. They include the browser's own parts, which have
    /// <see cref="BrowserExtensionSource.BuiltIn"/>, as far as the profile lists them.
    /// </summary>
    public IReadOnlyList<BrowserExtensionInfo> Extensions { get; }

    /// <summary>What is missing or was changed, such as a damaged entry. It never quotes the content of a file.</summary>
    public IReadOnlyList<OfficeDiagnostic> Diagnostics { get; }
}

/// <summary>Limits for reading a profile's list of extensions.</summary>
[PowerForge.Fluent.Fluent]
public sealed class BrowserExtensionsLoadOptions {
    /// <summary>Maximum size of each of the browser's own files. Defaults to 64 MiB. An extension's manifest and translations have a lower, fixed limit.</summary>
    public long MaxInputBytes { get; set; } = 64L * 1024L * 1024L;

    /// <summary>Maximum number of extensions. Defaults to 10,000.</summary>
    public int MaxExtensions { get; set; } = 10_000;

    internal BrowserExtensionsLoadOptions Snapshot() {
        var copy = (BrowserExtensionsLoadOptions)MemberwiseClone();
        ArgumentOutOfRangeException.ThrowIfLessThan(copy.MaxInputBytes, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(copy.MaxExtensions, 1);
        return copy;
    }
}
