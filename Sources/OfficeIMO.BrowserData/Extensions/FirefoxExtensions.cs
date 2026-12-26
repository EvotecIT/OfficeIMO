namespace OfficeIMO.BrowserData;

/// <summary>Reads Firefox's "extensions.json", which already has the names and descriptions of the extensions' own translations.</summary>
internal static class FirefoxExtensions {
    private const string FileName = "extensions.json", Addons = "addons", StoreFiles = "https://addons.mozilla.org/";
    // nsIBlocklistService values.
    private const long SoftBlocked = 1, HardBlocked = 2;

    internal static BrowserExtensionsResult Read(BrowserProfile profile, BrowserExtensionsLoadOptions options, CancellationToken cancellationToken) {
        string json = StoredText.Read(profile.FileIn(FileName), options.MaxInputBytes, cancellationToken)
            ?? throw new FileNotFoundException("The profile has no list of extensions yet.", profile.FileIn(FileName));
        var findings = new StoredFindings(ExtensionValues.Format);
        var extensions = new List<BrowserExtensionInfo>();
        int count = 0;
        bool isDamaged = false;
        try {
            IEnumerable<JsonMembers.Member> addons = StoredObject.Parse(json).Items(Addons) ?? throw new InvalidDataException();
            foreach (JsonMembers.Member addon in addons) {
                cancellationToken.ThrowIfCancellationRequested();
                ExtensionValues.CheckCount(++count, options);
                if (ReadAddon(profile, addon, findings) is { } extension) extensions.Add(extension);
            }
        } catch (InvalidDataException) {
            isDamaged = true;
            findings.Add("The browser's list of extensions is damaged, so some are missing", FileName);
        }
        if (isDamaged && extensions.Count == 0) throw new OfficeInvalidFileException(BrowserBookmarks.LimitOwner, $"The profile's {FileName} file is damaged.");
        return ExtensionValues.Result(extensions, findings);
    }

    private static BrowserExtensionInfo? ReadAddon(BrowserProfile profile, JsonMembers.Member member, StoredFindings findings) {
        try {
            StoredObject? addon = StoredObject.From(member);
            if (StoredText.Display(addon?.Text("id")) is not { } id) {
                findings.Add("A damaged entry is left out", Addons);
                return null;
            }
            // Firefox lists a copy that another one with the same id replaces, and one it is about to remove.
            if (addon!.Flag("visible") == false || addon.Flag("pendingUninstall") == true) return null;
            BrowserExtensionKind kind = addon.Text("type") switch {
                "extension" => BrowserExtensionKind.Extension,
                "theme" => BrowserExtensionKind.Theme,
                "locale" => BrowserExtensionKind.LanguagePack,
                "dictionary" => BrowserExtensionKind.Dictionary,
                _ => BrowserExtensionKind.Unknown
            };
            StoredObject? texts = addon.Object("defaultLocale"), required = addon.Object("userPermissions"), requested = addon.Object("requestedPermissions");
            var extension = new BrowserExtensionInfo(profile, id) {
                Name = StoredText.Display(texts?.Text("name")),
                Description = StoredText.Display(texts?.Text("description"), ExtensionValues.LongestDescription),
                Version = StoredText.Display(addon.Text("version")),
                ManifestVersion = ExtensionValues.ManifestVersion(addon.Whole("manifestVersion")),
                Kind = kind,
                Installed = Time(addon, "installDate"),
                Updated = Time(addon, "updateDate")
            };
            bool isComplete = addon.IsObjectOrMissing("userPermissions") && addon.IsObjectOrMissing("requestedPermissions"), areSitesComplete = isComplete;
            // Themes, language packs and dictionaries can't ask for any.
            if (required != null || kind is not (BrowserExtensionKind.Extension or BrowserExtensionKind.Unknown)) {
                extension.Permissions = ExtensionValues.Names(ref isComplete, required?.Items("permissions", ref isComplete), requested?.Items("permissions", ref isComplete));
                extension.Sites = ExtensionValues.Sites(ref areSitesComplete, required?.Items("origins", ref areSitesComplete), requested?.Items("origins", ref areSitesComplete));
                extension.AreSitesComplete = areSitesComplete;
            }
            if (!isComplete || !areSitesComplete) findings.Add(ExtensionValues.UnclearAccess, Addons);
            SetSource(extension, addon);
            SetState(extension, addon, findings);
            return extension;
        } catch (InvalidDataException) {
            findings.Add("A damaged entry is left out", Addons);
            return null;
        }
    }

    private static DateTimeOffset? Time(StoredObject addon, string name) =>
        addon.Whole(name) is > 0 and < long.MaxValue / 1000 and long value ? BookmarkText.FromUnixMicroseconds(value * 1000) : null;

    private static void SetSource(BrowserExtensionInfo extension, StoredObject addon) {
        string? place = addon.Text("location"), how = addon.Object("installTelemetryInfo")?.Text("source");
        // Only whether the file came from the store is looked at. The rest of the address isn't kept.
        bool isFromStore = how is "amo" or "disco" or "rtamo" || addon.Text("sourceURI")?.StartsWith(StoreFiles, StringComparison.Ordinal) == true;
        extension.Source = place switch {
            "app-builtin" or "app-builtin-addons" or "app-system-addons" or "app-system-defaults" or "app-system-profile" => BrowserExtensionSource.BuiltIn,
            "app-global" or "app-system-local" or "app-system-share" or "app-system-user" => BrowserExtensionSource.OtherProgram,
            _ when how == "enterprise-policy" => BrowserExtensionSource.Policy,
            _ when addon.Flag("foreignInstall") == true => BrowserExtensionSource.OtherProgram,
            _ => isFromStore ? BrowserExtensionSource.Store : BrowserExtensionSource.Unknown
        };
        if (isFromStore && extension.Source is BrowserExtensionSource.Store or BrowserExtensionSource.Policy && IsStoreId(extension.Id))
            extension.StoreUrl = "https://addons.mozilla.org/firefox/addon/" + Uri.EscapeDataString(extension.Id) + "/";
    }

    // The store takes "name@domain" and "{guid}".
    private static bool IsStoreId(string id) => id.All(static character => character is >= 'a' and <= 'z' or >= 'A' and <= 'Z' or >= '0' and <= '9' or '@' or '.' or '_' or '-' or '{' or '}');

    private static void SetState(BrowserExtensionInfo extension, StoredObject addon, StoredFindings findings) {
        var reasons = new List<BrowserExtensionDisabledReason>();
        long blocked = addon.Whole("blocklistState") ?? 0;
        bool isTurnedOffByFirefox = addon.Flag("appDisabled") == true, isSoftBlocked = addon.Flag("softDisabled") == true;
        if (addon.Flag("userDisabled") == true) reasons.Add(BrowserExtensionDisabledReason.User);
        if (isTurnedOffByFirefox && blocked == HardBlocked || isSoftBlocked && blocked == SoftBlocked) reasons.Add(BrowserExtensionDisabledReason.Blocked);
        else if (isTurnedOffByFirefox) reasons.Add(addon.Whole("signedState") <= 0 ? BrowserExtensionDisabledReason.NotVerified : BrowserExtensionDisabledReason.Incompatible);
        // The first two decide whether it is listed.
        bool isClear = new[] { "visible", "pendingUninstall", "active", "userDisabled", "appDisabled", "softDisabled" }.All(addon.IsFlagOrMissing)
            && addon.IsWholeOrMissing("blocklistState", 0, 5) && addon.IsWholeOrMissing("signedState", -2, 4);
        if (!isClear) findings.Add(ExtensionValues.UnclearState, Addons);
        // A theme is off while another one is used.
        bool isOn = addon.Flag("active") ?? reasons.Count == 0;
        extension.IsEnabled = !isOn ? false : isClear ? true : null;
        if (isOn) return;
        if (reasons.Count == 0) reasons.Add(BrowserExtensionDisabledReason.Other);
        extension.DisabledReasons = reasons;
    }
}
