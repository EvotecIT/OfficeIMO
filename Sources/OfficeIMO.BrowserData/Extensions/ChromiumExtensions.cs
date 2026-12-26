namespace OfficeIMO.BrowserData;

/// <summary>Reads "extensions.settings" of a Chromium profile, and the manifests and translations in its Extensions folder.</summary>
internal static class ChromiumExtensions {
    private const string List = "extensions.settings", Folder = "Extensions";
    private const string ChromeStoreUpdates = "https://clients2.google.com/service/update2/crx", EdgeStoreUpdates = "https://edge.microsoft.com/extensionwebstorebase/v1/crx";
    // Chromium's ManifestLocation values.
    private const long Internal = 1, ExternalFile = 2, ExternalRegistry = 3, Unpacked = 4, Component = 5, ExternalDownload = 6, PolicyDownload = 7,
        CommandLine = 8, Policy = 9, ExternalComponent = 10;
    private const int BookmarkApp = 1 << 4, Malware = 1, HighestBlockState = 15;

    internal static BrowserExtensionsResult Read(BrowserProfile profile, BrowserExtensionsLoadOptions options, CancellationToken cancellationToken) {
        var findings = new StoredFindings(ExtensionValues.Format);
        ChromiumPreferences preferences = ChromiumPreferences.Open(profile, options.MaxInputBytes, findings, cancellationToken);
        var files = new ExtensionFiles(profile, findings, cancellationToken);
        var extensions = new Dictionary<string, BrowserExtensionInfo?>(StringComparer.Ordinal);
        Exception? failure = null;
        foreach (JsonMembers.Member list in preferences.All(List)) {
            if (!list.IsObject) {
                DamagedList();
                continue;
            }
            try {
                foreach (JsonMembers.Member entry in list.Members) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (!IsId(entry.Name)) findings.Add("An entry whose name isn't an extension id is left out", List);
                    else if (!extensions.ContainsKey(entry.Name)) {
                        extensions.Add(entry.Name, ReadEntry(profile, entry, files, findings));
                        ExtensionValues.CheckCount(extensions.Count, options);
                    }
                }
            } catch (InvalidDataException) {
                DamagedList();
            }
        }
        BrowserExtensionInfo[] known = extensions.Values.OfType<BrowserExtensionInfo>().ToArray();
        // An empty result must not look like a profile without extensions when the list couldn't be read.
        failure ??= preferences.Failure;
        if (known.Length == 0 && failure != null) throw failure;
        return ExtensionValues.Result(known, findings);

        void DamagedList() {
            findings.Add("The browser's list of extensions is damaged, so some are missing", List);
            failure ??= new OfficeInvalidFileException(BrowserBookmarks.LimitOwner, "The profile's list of extensions is damaged.");
        }
    }

    /// <summary>Chromium ids are 32 letters from a to p. Only such a name may become a part of a path.</summary>
    private static bool IsId(string text) => text.Length == 32 && text.All(static character => character is >= 'a' and <= 'p');

    private static BrowserExtensionInfo? ReadEntry(BrowserProfile profile, JsonMembers.Member member, ExtensionFiles files, StoredFindings findings) {
        try {
            if (StoredObject.From(member) is not { } entry) {
                findings.Add("A damaged entry is left out", member.Name);
                return null;
            }
            // The bits of a value outside the browser's range mean nothing.
            long flags = HasClearFlags(entry) ? entry.Whole("creation_flags") ?? 0 : 0;
            long? state = entry.Whole("state");
            // The browser also keeps notes about extensions it no longer has, and about its own parts. Those have no place.
            bool hasPlace = entry.TryGet("location", out _), hasPath = entry.TryGet("path", out _);
            if ((flags & BookmarkApp) != 0 || state == 2 || !hasPlace && !hasPath) return null;
            if (entry.Whole("location") is not { } location || entry.Text("path") is not { } path) {
                if (hasPath || entry.Whole("location") is not (Component or ExternalComponent)) findings.Add("A damaged entry is left out", member.Name);
                return null;
            }
            var extension = new BrowserExtensionInfo(profile, member.Name) {
                Installed = Time(entry, "first_install_time"),
                Updated = Time(entry, "last_update_time") ?? Time(entry, "install_time")
            };
            bool isUnpacked = location is Unpacked or CommandLine;
            // The folder of an unpacked extension can be anywhere, so it's only named.
            if (isUnpacked) extension.UnpackedFolder = StoredText.Display(path, ExtensionValues.LongestPath);
            StoredObject? manifest = entry.Object("manifest") ?? (isUnpacked ? null : files.Manifest(member.Name, path));
            if (manifest != null) ReadManifest(extension, manifest, files, isUnpacked ? null : path);
            SetSource(extension, location, entry.Flag("from_webstore") == true || (flags & 1 << 3) != 0, manifest?.Text("update_url"));
            SetState(extension, entry, state, findings);
            SetPermissions(extension, entry, manifest, findings);
            return extension;
        } catch (InvalidDataException) {
            findings.Add("A damaged entry is left out", member.Name);
            return null;
        }
    }

    private static bool HasClearFlags(StoredObject entry) => entry.IsWholeOrMissing("creation_flags", 0, int.MaxValue);

    private static DateTimeOffset? Time(StoredObject entry, string name) => entry.Whole(name) is { } value ? BookmarkText.FromWindowsMicroseconds(value) : null;

    private static void ReadManifest(BrowserExtensionInfo extension, StoredObject manifest, ExtensionFiles files, string? path) {
        var messages = new Lazy<ExtensionMessages>(() => files.Messages(extension.Id, path, manifest.Text("current_locale"), manifest.Text("default_locale")));
        extension.Name = StoredText.Display(ExtensionMessages.Resolve(manifest.Text("name"), messages));
        extension.Description = StoredText.Display(ExtensionMessages.Resolve(manifest.Text("description"), messages), ExtensionValues.LongestDescription);
        extension.Version = StoredText.Display(manifest.Text("version"));
        extension.ManifestVersion = ExtensionValues.ManifestVersion(manifest.Whole("manifest_version"));
        extension.Kind = manifest.TryGet("theme", out _) ? BrowserExtensionKind.Theme : manifest.TryGet("app", out _) ? BrowserExtensionKind.App : BrowserExtensionKind.Extension;
    }

    private static void SetSource(BrowserExtensionInfo extension, long location, bool isFromStore, string? updateUrl) {
        extension.Source = location switch {
            Internal when isFromStore || updateUrl is ChromeStoreUpdates or EdgeStoreUpdates => BrowserExtensionSource.Store,
            ExternalFile or ExternalRegistry or ExternalDownload => BrowserExtensionSource.OtherProgram,
            PolicyDownload or Policy => BrowserExtensionSource.Policy,
            Unpacked or CommandLine => BrowserExtensionSource.Unpacked,
            Component or ExternalComponent => BrowserExtensionSource.BuiltIn,
            _ => BrowserExtensionSource.Unknown
        };
        // The store signs what these places download, and the id is made from that key. Any folder or file can claim an update address.
        if (location is not (Internal or ExternalDownload or PolicyDownload)) return;
        extension.StoreUrl = updateUrl switch {
            ChromeStoreUpdates => "https://chromewebstore.google.com/detail/" + extension.Id,
            EdgeStoreUpdates => "https://microsoftedge.microsoft.com/addons/detail/" + extension.Id,
            _ => null
        };
    }

    private static void SetState(BrowserExtensionInfo extension, StoredObject entry, long? state, StoredFindings findings) {
        // Parts of the browser are always on.
        if (extension.Source == BrowserExtensionSource.BuiltIn) return;
        var reasons = new List<BrowserExtensionDisabledReason>();
        // The place and the flags decide whether it is a part of the browser and whether it's listed at all.
        bool isClear = entry.IsWholeOrMissing("location", Internal, ExternalComponent) && HasClearFlags(entry)
            && entry.IsWholeOrMissing("state", 0, 1) && entry.IsWholeOrMissing("blacklist_state", 0, HighestBlockState)
            && entry.IsWholeOrMissing("omaha_blocklist_state", 0, HighestBlockState) && entry.IsWholeOrMissing("extension_telemetry_service_blocklist_state", 0, HighestBlockState);
        if (entry.Items("disable_reasons") is { } list) {
            foreach (JsonMembers.Member item in list) {
                if (StoredObject.Whole(item) is >= 0 and { } value) Add(value);
                else isClear = false;
            }
        } else if (entry.Whole("disable_reasons") is >= 0 and { } bits) {
            // Until 2025 the reasons were the bits of one number.
            for (int bit = 0; bit < 62; bit++) if ((bits & 1L << bit) != 0) Add(1L << bit);
        } else isClear &= !entry.TryGet("disable_reasons", out _);
        if (entry.Whole("blacklist_state") == Malware || IsMalware("omaha_blocklist_state") || IsMalware("extension_telemetry_service_blocklist_state"))
            reasons.Add(BrowserExtensionDisabledReason.Blocked);
        if (reasons.Count == 0 && state == 0) reasons.Add(BrowserExtensionDisabledReason.Other);
        extension.DisabledReasons = reasons.Distinct().ToArray();
        extension.IsEnabled = reasons.Count > 0 ? false : isClear ? true : null;
        if (!isClear) findings.Add(ExtensionValues.UnclearState, extension.Id);

        bool IsMalware(string name) => entry.Whole(name) is > 0 and <= HighestBlockState and { } value && (value & Malware) != 0;
        void Add(long reason) {
            if (reason != 0) reasons.Add(Reason(reason));
        }
    }

    // Chromium's disable_reason::DisableReason values.
    private static BrowserExtensionDisabledReason Reason(long value) => value switch {
        1 => BrowserExtensionDisabledReason.User,
        1 << 1 => BrowserExtensionDisabledReason.MorePermissions,
        1 << 3 => BrowserExtensionDisabledReason.Incompatible,
        1 << 4 or 1 << 8 or 1 << 20 => BrowserExtensionDisabledReason.NotVerified,
        1 << 9 => BrowserExtensionDisabledReason.Blocked,
        1 << 10 => BrowserExtensionDisabledReason.Damaged,
        1 << 11 or 1 << 13 or 1 << 15 => BrowserExtensionDisabledReason.AwaitingApproval,
        1 << 14 or 1 << 16 or 1 << 22 or 1 << 26 => BrowserExtensionDisabledReason.Policy,
        1 << 23 => BrowserExtensionDisabledReason.UnsupportedManifestVersion,
        1 << 24 => BrowserExtensionDisabledReason.DeveloperModeOff,
        1 << 27 => BrowserExtensionDisabledReason.AnotherExtension,
        _ => BrowserExtensionDisabledReason.Other
    };

    private static void SetPermissions(BrowserExtensionInfo extension, StoredObject entry, StoredObject? manifest, StoredFindings findings) {
        bool isComplete = true, areSitesComplete = true;
        bool? isLimited = entry.Flag("withholding_permissions");
        extension.IsSiteAccessLimited = isLimited;
        // Without a clear answer here, the list of sites could be too long as well as too short.
        bool isUnclear = !entry.IsFlagOrMissing("withholding_permissions");
        if (entry.Object("active_permissions") is { } active) {
            extension.Permissions = ExtensionValues.Names(ref isComplete, active.Items("api", ref isComplete), active.Items("manifest_permissions", ref isComplete));
            IReadOnlyList<string> pages = ExtensionValues.Sites(ref areSitesComplete, active.Items("explicit_host", ref areSitesComplete));
            IReadOnlyList<string> scripts = ExtensionValues.Sites(ref areSitesComplete, active.Items("scriptable_host", ref areSitesComplete));
            if (isLimited == true) {
                StoredObject? granted = entry.Object("runtime_granted_permissions");
                areSitesComplete &= entry.IsObjectOrMissing("runtime_granted_permissions");
                // The browser stores the user's choice as it was made, which can be wider than what the extension asked for.
                pages = SitePattern.Common(pages, ExtensionValues.Sites(ref areSitesComplete, granted?.Items("explicit_host", ref areSitesComplete)), ref areSitesComplete);
                scripts = SitePattern.Common(scripts, ExtensionValues.Sites(ref areSitesComplete, granted?.Items("scriptable_host", ref areSitesComplete)), ref areSitesComplete);
            }
            if (!isUnclear) extension.Sites = pages.Concat(scripts).Distinct(StringComparer.Ordinal).ToArray();
        } else if (entry.TryGet("active_permissions", out _) || !entry.IsObjectOrMissing("manifest")) {
            isUnclear = true;
        } else if (manifest != null) {
            // Manifest version 2 mixes both kinds in one list.
            IReadOnlyList<string> asked = ExtensionValues.Names(ref isComplete, manifest.Items("permissions", ref isComplete));
            extension.Permissions = asked.Where(static name => !ExtensionValues.IsSitePattern(name)).ToArray();
            // What is left after a limit is only in the permissions above.
            if (isLimited != true && !isUnclear) {
                var lists = new List<IEnumerable<JsonMembers.Member>?> { manifest.Items("host_permissions", ref areSitesComplete) };
                foreach (JsonMembers.Member item in manifest.Items("content_scripts", ref areSitesComplete) ?? Array.Empty<JsonMembers.Member>()) {
                    StoredObject? script = StoredObject.From(item);
                    areSitesComplete &= script != null;
                    lists.Add(script?.Items("matches", ref areSitesComplete));
                }
                extension.Sites = ExtensionValues.Sites(ref areSitesComplete, lists.ToArray())
                    .Concat(SitePattern.Known(asked.Where(ExtensionValues.IsSitePattern), ref areSitesComplete)).Distinct(StringComparer.Ordinal).ToArray();
                areSitesComplete &= isComplete;
            }
        }
        extension.AreSitesComplete = areSitesComplete;
        if (!isComplete || !areSitesComplete || isUnclear) findings.Add(ExtensionValues.UnclearAccess, extension.Id);
    }
}

/// <summary>What the lists of both browser families share.</summary>
internal static class ExtensionValues {
    internal const string Format = "Browser extensions";
    internal const int LongestDescription = 1000, LongestPath = 1000;
    internal const string UnclearAccess = "A part of an extension's permissions or sites isn't clear, so it may be allowed more than the lists say",
        UnclearState = "A part of an extension's state isn't clear, so it may be turned on or off";

    internal static void CheckCount(int count, BrowserExtensionsLoadOptions options) {
        if (count > options.MaxExtensions) {
            throw new OfficeLimitExceededException(BrowserBookmarks.LimitOwner, nameof(BrowserExtensionsLoadOptions.MaxExtensions), options.MaxExtensions, count,
                "The profile lists more extensions than the configured limit.");
        }
    }

    internal static BrowserExtensionsResult Result(IEnumerable<BrowserExtensionInfo> extensions, StoredFindings findings) => new(
        extensions.OrderBy(static extension => extension.Name == null).ThenBy(static extension => extension.Name, StringComparer.OrdinalIgnoreCase)
            .ThenBy(static extension => extension.Id, StringComparer.Ordinal).ToArray(), findings.ToArray());

    internal static int? ManifestVersion(long? value) => value is > 0 and < 100 ? (int)value : null;

    internal static bool IsSitePattern(string name) => name == "<all_urls>" || name.IndexOf("://", StringComparison.Ordinal) >= 0;

    /// <summary>As <see cref="Names"/>, for lists of sites. A text that isn't a pattern is left out like an item without a name.</summary>
    internal static IReadOnlyList<string> Sites(ref bool isComplete, params IEnumerable<JsonMembers.Member>?[] lists) => SitePattern.Known(Names(ref isComplete, lists), ref isComplete);

    /// <summary>
    /// The names in several lists, each once. A permission with details is an object whose first member is its name; the details, such as
    /// single devices or files, are left out.
    /// </summary>
    /// <param name="isComplete">Set to false when an item has no name that can be read.</param>
    /// <param name="lists">The lists. One that is null is empty.</param>
    internal static IReadOnlyList<string> Names(ref bool isComplete, params IEnumerable<JsonMembers.Member>?[] lists) {
        var names = new List<string>();
        var known = new HashSet<string>(StringComparer.Ordinal);
        foreach (JsonMembers.Member item in lists.SelectMany(static list => list ?? Array.Empty<JsonMembers.Member>())) {
            string? name = item.IsObject ? item.Members.Select(static member => member.Name).FirstOrDefault() : StoredObject.Text(item);
            if (StoredText.Display(name, LongestPath) is not { } text) isComplete = false;
            else if (known.Add(text)) names.Add(text);
        }
        return names;
    }
}
