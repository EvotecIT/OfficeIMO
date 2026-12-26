using OfficeIMO.Core.Internal;

namespace OfficeIMO.OpenDocument;

internal sealed partial class OdfPackage {
    private static readonly DateTimeOffset DeterministicTimestamp = new DateTimeOffset(1980, 1, 1, 0, 0, 0, TimeSpan.Zero);
    private readonly List<OdfPackageEntry> _entries = new List<OdfPackageEntry>();
    private readonly Dictionary<string, OdfPackageEntry> _entriesByName = new Dictionary<string, OdfPackageEntry>(StringComparer.Ordinal);
    private readonly List<OdfDiagnostic> _diagnostics = new List<OdfDiagnostic>();
    private readonly OdfLoadOptions _loadOptions;
    private bool _entryGraphChanged;
    private bool _sourceIsEncrypted;
    private bool? _pendingOutputEncrypted;
    internal int ContentEditVersion { get; private set; }
    internal int ExternalXmlEditVersion { get; private set; }
    internal int StyleLookupVersion { get; private set; }

    private OdfPackage(OdfDocumentKind kind, OdfVersion version, OdfLoadOptions loadOptions) {
        Kind = kind;
        Version = version;
        _loadOptions = loadOptions;
    }

    internal OdfDocumentKind Kind { get; }
    internal OdfVersion Version { get; private set; }
    internal string MediaType => OdfMediaTypes.ForKind(Kind);
    internal IReadOnlyList<OdfDiagnostic> Diagnostics => _diagnostics;
    internal IReadOnlyList<OdfPackageEntry> Entries => _entries.Where(entry => !entry.IsRemoved).ToList();
    internal bool IsSigned => _entries.Any(entry => !entry.IsRemoved && IsSignatureCandidatePath(entry.Name) &&
        IsSignatureEntry(entry.Name, entry.GetBytesForSave()));
    internal bool SourceIsEncrypted => _sourceIsEncrypted;

    internal static OdfPackage Create(OdfDocumentKind kind, OdfVersion version = OdfVersion.V1_4) {
        var package = new OdfPackage(kind, version, new OdfLoadOptions().Normalize());
        package.AddInitialEntry("mimetype", Encoding.ASCII.GetBytes(OdfMediaTypes.ForKind(kind)), OdfMediaTypes.ForKind(kind));
        package.AddInitialXml("content.xml", OdfPackageTemplates.CreateContent(kind, version), "text/xml");
        package.AddInitialXml("styles.xml", OdfPackageTemplates.CreateStyles(version), "text/xml");
        package.AddInitialXml("meta.xml", OdfPackageTemplates.CreateMetadata(version), "text/xml");
        package.AddInitialXml("settings.xml", OdfPackageTemplates.CreateSettings(version), "text/xml");
        package.AddInitialXml("META-INF/manifest.xml", OdfPackageTemplates.CreateManifest(kind, version), "text/xml");
        package._entryGraphChanged = true;
        return package;
    }

    // Path and stream loads accept a ZIP package or a flat XML document (.fodt, .fods, .fodp, .fodg) and tell them apart by content.
    internal static OdfPackage Load(string path, OdfLoadOptions? options, out string fullPath, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(path);
        fullPath = Path.GetFullPath(path);
        if (!File.Exists(fullPath)) throw new FileNotFoundException($"OpenDocument file '{fullPath}' does not exist.", fullPath);
        OdfLoadOptions effective = (options ?? new OdfLoadOptions()).Normalize();
        var info = new FileInfo(fullPath);
        if (info.Length > effective.MaxInputBytes) {
            throw OdfAdmission.Limit(nameof(OdfLoadOptions.MaxInputBytes), effective.MaxInputBytes);
        }
        using var stream = new FileStream(fullPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        return LoadSnapshot(OdfAdmission.ReadSnapshot(stream, effective.MaxInputBytes, cancellationToken), effective, cancellationToken);
    }

    internal static OdfPackage Load(Stream stream, OdfLoadOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanRead) throw new ArgumentException("OpenDocument stream must be readable.", nameof(stream));
        OdfLoadOptions effective = (options ?? new OdfLoadOptions()).Normalize();
        byte[] bytes = OdfAdmission.ReadSnapshot(stream, effective.MaxInputBytes, cancellationToken);
        return LoadSnapshot(bytes, effective, cancellationToken);
    }

    /// <summary>Loads a snapshot this loader owns, as a flat XML document when it starts with markup and as a ZIP package otherwise.</summary>
    internal static OdfPackage LoadSnapshot(byte[] snapshot, OdfLoadOptions effective, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        return OdfFlatXml.IsFlatXml(snapshot)
            ? OdfDocument.LoadFlatPackage(snapshot, effective, cancellationToken)
            : LoadOwnedSnapshot(snapshot, effective, cancellationToken);
    }

    internal static OdfPackage Load(byte[] packageBytes, OdfLoadOptions? options = null) {
        ArgumentNullException.ThrowIfNull(packageBytes);
        OdfLoadOptions effective = (options ?? new OdfLoadOptions()).Normalize();
        if (packageBytes.LongLength > effective.MaxInputBytes) {
            throw OdfAdmission.Limit(nameof(OdfLoadOptions.MaxInputBytes), effective.MaxInputBytes);
        }
        return LoadOwnedSnapshot(effective.DeferBinaryPayloads ? (byte[])packageBytes.Clone() : packageBytes, effective);
    }

    // Stream and path loaders already own the snapshot. Deferred entry ranges can keep it directly.
    internal static OdfPackage LoadOwnedSnapshot(byte[] compressedSnapshot, OdfLoadOptions effective, CancellationToken cancellationToken = default) {
        if (compressedSnapshot.LongLength > effective.MaxInputBytes) {
            throw OdfAdmission.Limit(nameof(OdfLoadOptions.MaxInputBytes), effective.MaxInputBytes);
        }
        using var packageStream = new MemoryStream(compressedSnapshot, writable: false);

        var loaded = new List<OdfPackageEntry>();
        var exactNames = new HashSet<string>(StringComparer.Ordinal);
        var foldedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        long totalUncompressed = 0;
        long totalRead = 0;

        using (var archive = new ZipArchive(packageStream, ZipArchiveMode.Read, leaveOpen: true)) {
            if (archive.Entries.Count > effective.MaxEntries) {
                throw OdfAdmission.Limit(nameof(OdfLoadOptions.MaxEntries), effective.MaxEntries);
            }
            var entryMetadata = OfficeIMO.Provenance.OfficeProvenanceZip.GetInputEntryMetadata(compressedSnapshot, archive);

            for (int archiveOrdinal = 0; archiveOrdinal < archive.Entries.Count; archiveOrdinal++) {
                cancellationToken.ThrowIfCancellationRequested();
                ZipArchiveEntry archiveEntry = archive.Entries[archiveOrdinal];
                string normalized = OfficeArchiveSafety.NormalizeEntryName(archiveEntry.FullName);
                // Some programs on Windows separate folders with a backslash. The name is checked and kept with the slash that ZIP asks for.
                string storedName = archiveEntry.FullName;
                if (!string.Equals(normalized, storedName.Replace('\\', '/'), StringComparison.Ordinal) || OfficeArchiveSafety.IsUnsafePath(normalized)) {
                    throw new InvalidDataException($"OpenDocument package contains unsafe or non-canonical entry path '{archiveEntry.FullName}'.");
                }
                bool isDirectory = normalized.EndsWith("/", StringComparison.Ordinal);
                if (OfficeArchiveSafety.ComputeDepth(normalized, isDirectory) > effective.MaxDepth) {
                    throw OdfAdmission.Limit(nameof(OdfLoadOptions.MaxDepth), effective.MaxDepth);
                }
                if (!exactNames.Add(normalized) || !foldedNames.Add(normalized)) {
                    throw new InvalidDataException($"OpenDocument package contains duplicate or case-ambiguous entry '{normalized}'.");
                }
                if (!OfficeArchiveSafety.TryGetLength(archiveEntry, out long length)) {
                    throw new InvalidDataException($"OpenDocument entry '{normalized}' has unreadable length metadata.");
                }
                if (length > effective.MaxEntryUncompressedBytes) {
                    throw OdfAdmission.Limit(nameof(OdfLoadOptions.MaxEntryUncompressedBytes), effective.MaxEntryUncompressedBytes);
                }
                if (OfficeArchiveSafety.IsCompressionRatioExceeded(archiveEntry, length, effective.MaxCompressionRatio)) {
                    double ratio = (double)length / archiveEntry.CompressedLength;
                    throw OfficePackageSecurityInspector.LimitExceeded(
                        OfficePackageSecurityRule.CompressionRatio, $"OpenDocument entry '{normalized}' exceeds MaxCompressionRatio ({effective.MaxCompressionRatio.ToString(CultureInfo.InvariantCulture)}).",
                        ratio, effective.MaxCompressionRatio, normalized, OfficeLimitOwners.OpenDocument);
                }
                if (length > effective.MaxTotalUncompressedBytes - totalUncompressed) {
                    throw OdfAdmission.Limit(nameof(OdfLoadOptions.MaxTotalUncompressedBytes), effective.MaxTotalUncompressedBytes);
                }
                totalUncompressed += length;

                long remainingTotal = effective.MaxTotalUncompressedBytes - totalRead;
                long readLimit = Math.Min(effective.MaxEntryUncompressedBytes, remainingTotal);
                DateTimeOffset timestamp;
                try { timestamp = archiveEntry.LastWriteTime; } catch { timestamp = DeterministicTimestamp; }
                var metadata = entryMetadata[archiveEntry];
                if (effective.DeferBinaryPayloads && !isDirectory && IsBinaryPayloadPath(normalized)) {
                    int sourceOrdinal = archiveOrdinal;
                    loaded.Add(new OdfPackageEntry(normalized, length,
                        token => OdfDeferredEntryStream.Open(compressedSnapshot, sourceOrdinal, storedName, length, metadata, token), timestamp));
                } else {
                    byte[] data = ReadEntryBytes(compressedSnapshot, archiveEntry, metadata, length, readLimit);
                    totalRead = checked(totalRead + data.LongLength);
                    loaded.Add(new OdfPackageEntry(normalized, data, null, timestamp, isNew: false));
                }
            }
        }

        OdfPackageEntry mimetypeEntry = loaded.FirstOrDefault(entry => entry.Name == "mimetype")
            ?? throw new InvalidDataException("OpenDocument package is missing 'mimetype'.");
        string mediaType = Encoding.ASCII.GetString(mimetypeEntry.GetOriginalBytes());
        if (!OdfMediaTypes.TryGetKind(mediaType, out OdfDocumentKind kind)) {
            throw new InvalidDataException($"Unsupported OpenDocument media type '{mediaType}'.");
        }

        OdfPackageEntry manifestEntry = loaded.FirstOrDefault(entry => entry.Name == "META-INF/manifest.xml")
            ?? throw new InvalidDataException("OpenDocument package is missing 'META-INF/manifest.xml'.");
        XDocument manifest = manifestEntry.GetXml(effective.MaxXmlCharacters, effective.MaxXmlDepth);
        XElement manifestRoot = manifest.Root ?? throw new InvalidDataException("OpenDocument manifest has no root element.");
        bool earlierNames = UseCurrentManifestNames(manifestRoot);
        if (manifestRoot.Name != OdfNamespaces.Manifest + "manifest") {
            throw new InvalidDataException("OpenDocument manifest root must be 'manifest:manifest'.");
        }

        XElement? packageRootEntry = manifestRoot.Elements(OdfNamespaces.Manifest + "file-entry")
            .FirstOrDefault(element => (string?)element.Attribute(OdfNamespaces.Manifest + "full-path") == "/");
        string? manifestMediaType = (string?)packageRootEntry?.Attribute(OdfNamespaces.Manifest + "media-type");
        if (!string.Equals(mediaType, manifestMediaType, StringComparison.Ordinal)) {
            throw new InvalidDataException("OpenDocument mimetype does not match the root manifest media type.");
        }

        bool sourceIsEncrypted = manifestRoot.Descendants(OdfNamespaces.Manifest + "encryption-data").Any();
        if (sourceIsEncrypted) {
            DecryptLoadedEntries(loaded, manifestRoot, manifestEntry, effective);
        }
        effective.Password = null;
        if (earlierNames) UseCurrentPartNames(loaded);

        string? versionToken = (string?)manifestRoot.Attribute(OdfNamespaces.Manifest + "version")
            ?? (string?)packageRootEntry?.Attribute(OdfNamespaces.Manifest + "version");
        bool manifestVersionRecognized = OdfVersionExtensions.TryParse(versionToken, out OdfVersion version);
        string? partVersionToken = null;
        if (!manifestVersionRecognized && !TryReadPartVersion(loaded, effective, out version, out partVersionToken)) {
            version = OdfVersion.V1_4;
        } else if (!manifestVersionRecognized) {
            versionToken = partVersionToken;
        }

        var package = new OdfPackage(kind, version, effective);
        package._sourceIsEncrypted = sourceIsEncrypted;
        foreach (OdfPackageEntry entry in loaded) package.AddLoadedEntry(entry);
        if (!OdfZipHeaderInspector.StartsWithPlainMimetype(compressedSnapshot)) {
            package._diagnostics.Add(new OdfDiagnostic("ODF004", OfficeDiagnosticSeverity.Warning,
                "The 'mimetype' entry is not the first ZIP entry, stored without compression or an extra field. Saving writes it that way.", "mimetype"));
        }
        package.ApplyManifestMediaTypes(manifestRoot);
        if (!package.ContainsEntry("content.xml")) {
            throw new InvalidDataException("OpenDocument package is missing 'content.xml'.");
        }
        if (!manifestVersionRecognized && version == OdfVersion.V1_4 && !OdfVersionExtensions.TryParse(versionToken, out _)) {
            package._diagnostics.Add(new OdfDiagnostic("ODF003", OfficeDiagnosticSeverity.Warning,
                $"OpenDocument version '{versionToken ?? "<missing>"}' is not recognized; ODF 1.4 compatibility rules are used.", "META-INF/manifest.xml"));
        }
        return package;
    }

    /// <summary>The first programs that wrote OpenDocument still named the manifest the way OpenOffice.org 1 did.</summary>
    private static bool UseCurrentManifestNames(XElement root) {
        XNamespace earlier = "http://openoffice.org/2001/manifest";
        if (root.Name != earlier + "manifest") return false;
        foreach (XElement element in root.DescendantsAndSelf()) {
            if (element.Name.Namespace == earlier) element.Name = OdfNamespaces.Manifest + element.Name.LocalName;
            element.ReplaceAttributes(element.Attributes().Select(attribute =>
                attribute.IsNamespaceDeclaration && attribute.Value == earlier.NamespaceName ? new XAttribute(attribute.Name, OdfNamespaces.Manifest.NamespaceName)
                : attribute.Name.Namespace == earlier ? new XAttribute(OdfNamespaces.Manifest + attribute.Name.LocalName, attribute.Value) : attribute).ToArray());
        }
        return true;
    }

    /// <summary>Those programs also took lengths, fonts and margins from the original SVG and XSL namespaces instead of the OpenDocument ones.</summary>
    private static void UseCurrentPartNames(List<OdfPackageEntry> entries) {
        for (int index = 0; index < entries.Count; index++) {
            OdfPackageEntry entry = entries[index];
            if (entry.Name is not ("content.xml" or "styles.xml") && !entry.Name.EndsWith("/content.xml", StringComparison.Ordinal) &&
                !entry.Name.EndsWith("/styles.xml", StringComparison.Ordinal)) continue;
            string text = Encoding.UTF8.GetString(entry.GetOriginalBytes());
            string current = text.Replace("xmlns:svg=\"http://www.w3.org/2000/svg\"", "xmlns:svg=\"" + OdfNamespaces.Svg.NamespaceName + "\"")
                .Replace("xmlns:fo=\"http://www.w3.org/1999/XSL/Format\"", "xmlns:fo=\"" + OdfNamespaces.Fo.NamespaceName + "\"");
            if (current != text) entries[index] = new OdfPackageEntry(entry.Name, Encoding.UTF8.GetBytes(current), null, entry.LastWriteTime, isNew: false);
        }
    }

    internal static bool IsBinaryPayloadPath(string path) => path != "mimetype" &&
        !path.EndsWith("/", StringComparison.Ordinal) && !path.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)
        && !path.EndsWith(".rdf", StringComparison.OrdinalIgnoreCase);

    private static bool TryReadPartVersion(IEnumerable<OdfPackageEntry> entries, OdfLoadOptions options,
        out OdfVersion version, out string? versionToken) {
        foreach (string path in new[] { "content.xml", "styles.xml" }) {
            OdfPackageEntry? entry = entries.FirstOrDefault(candidate => candidate.Name == path);
            if (entry == null) continue;
            XDocument document = entry.GetXml(options.MaxXmlCharacters, options.MaxXmlDepth);
            versionToken = (string?)document.Root?.Attribute(OdfNamespaces.Office + "version");
            if (OdfVersionExtensions.TryParse(versionToken, out version)) return true;
        }
        version = OdfVersion.V1_4;
        versionToken = null;
        return false;
    }

    internal bool ContainsEntry(string name) => _entriesByName.TryGetValue(name, out OdfPackageEntry? entry) && !entry.IsRemoved;

    internal OdfPackageEntry GetRequiredEntry(string name) {
        if (!_entriesByName.TryGetValue(name, out OdfPackageEntry? entry) || entry.IsRemoved) {
            throw new InvalidDataException($"OpenDocument package entry '{name}' is missing.");
        }
        return entry;
    }

    internal XDocument GetXml(string name) => GetRequiredEntry(name).GetXml(_loadOptions.MaxXmlCharacters, _loadOptions.MaxXmlDepth);

    internal XDocument EnsureXml(string name, XDocument template, string mediaType) {
        if (!ContainsEntry(name)) {
            AddOrReplaceEntry(name, OdfXmlCodec.Save(template), mediaType);
        }
        return GetXml(name);
    }

    internal void MarkXmlDirty(string name) {
        GetRequiredEntry(name).MarkDirty();
        ExternalXmlEditVersion++;
        if (name == "content.xml" || name == "styles.xml") StyleLookupVersion++;
    }

    internal void MarkXmlDirtyFromDocument(string name) {
        if (name == "content.xml") ContentEditVersion++;
        GetRequiredEntry(name).MarkDirty();
        if (name == "content.xml" || name == "styles.xml") StyleLookupVersion++;
    }

    internal void AddDiagnostic(OdfDiagnostic diagnostic) {
        ArgumentNullException.ThrowIfNull(diagnostic);
        _diagnostics.Add(diagnostic);
    }

    internal void AddOrReplaceEntry(string name, byte[] data, string mediaType) {
        ValidateNewEntryName(name);
        if (name == "content.xml" || name == "styles.xml") {
            ExternalXmlEditVersion++;
            StyleLookupVersion++;
        }
        if (_entriesByName.TryGetValue(name, out OdfPackageEntry? existing)) {
            existing.ReplaceBytes(data, mediaType);
        } else {
            var entry = new OdfPackageEntry(name, data, mediaType, DeterministicTimestamp, isNew: true);
            _entries.Add(entry);
            _entriesByName.Add(name, entry);
        }
        _entryGraphChanged = true;
    }

    internal void RemoveEntry(string name) {
        if (_entriesByName.TryGetValue(name, out OdfPackageEntry? entry) && !entry.IsRemoved) {
            if (name == "content.xml" || name == "styles.xml") {
                ExternalXmlEditVersion++;
                StyleLookupVersion++;
            }
            entry.Remove();
            _entryGraphChanged = true;
        }
    }

    internal byte[] Write(OdfSaveOptions? options = null) {
        OdfSaveOptions effective = options ?? new OdfSaveOptions();
        ValidateEncryptionSaveOptions(effective);
        OdfVersion outputVersion = ResolveOutputVersion(effective.CompatibilityProfile);
        bool outputEncrypted = effective.Encryption != null;
        bool hasChanges = outputVersion != Version || _entryGraphChanged || _entries.Any(entry => entry.IsDirty) || outputEncrypted;
        if (hasChanges && IsSigned) {
            if (effective.SignatureHandling == OdfSignatureHandling.RejectInvalidation) {
                throw new InvalidOperationException("Saving this changed document would invalidate its signatures. Set SignatureHandling to RemoveInvalidated to continue.");
            }
            foreach (OdfPackageEntry signature in _entries.Where(entry =>
                IsSignatureCandidatePath(entry.Name) && IsSignatureEntry(entry.Name, entry.GetBytesForSave())).ToList()) {
                signature.Remove();
            }
            _entryGraphChanged = true;
        }

        if (outputVersion != Version) {
            UpdateXmlVersions(outputVersion);
            _entryGraphChanged = true;
        }
        if (_entryGraphChanged) {
            RebuildManifest(outputVersion);
        }

        var outputEntries = CreateOutputEntries(effective, outputEncrypted);
        byte[] output = OdfZipWriter.Write(outputEntries, effective.Deterministic);
        _pendingOutputEncrypted = outputEncrypted;
        Version = outputVersion;
        return output;
    }

    internal OdfSaveReport CreateSaveReport() {
        return new OdfSaveReport(
            _entries.Where(entry => !entry.IsRemoved && entry.IsDirty).Select(entry => entry.Name).ToArray(),
            _entries.Where(entry => !entry.IsRemoved && !entry.IsDirty).Select(entry => entry.Name).ToArray(),
            _entries.Where(entry => entry.IsRemoved).Select(entry => entry.Name).ToArray());
    }

    internal void AcceptChanges() {
        foreach (OdfPackageEntry entry in _entries.Where(entry => !entry.IsRemoved)) entry.AcceptChanges();
        foreach (OdfPackageEntry removed in _entries.Where(entry => entry.IsRemoved).ToList()) {
            _entries.Remove(removed);
            _entriesByName.Remove(removed.Name);
        }
        _entryGraphChanged = false;
        if (_pendingOutputEncrypted.HasValue) _sourceIsEncrypted = _pendingOutputEncrypted.Value;
        _pendingOutputEncrypted = null;
    }

    private void AddInitialEntry(string name, byte[] data, string? mediaType) {
        var entry = new OdfPackageEntry(name, data, mediaType, DeterministicTimestamp, isNew: true);
        _entries.Add(entry);
        _entriesByName.Add(name, entry);
    }

    private void AddInitialXml(string name, XDocument document, string mediaType) {
        AddInitialEntry(name, OdfXmlCodec.Save(document), mediaType);
        GetRequiredEntry(name).GetXml(_loadOptions.MaxXmlCharacters, _loadOptions.MaxXmlDepth);
    }

    private void AddLoadedEntry(OdfPackageEntry entry) {
        _entries.Add(entry);
        _entriesByName.Add(entry.Name, entry);
    }

    private void ApplyManifestMediaTypes(XElement manifestRoot) {
        foreach (XElement fileEntry in manifestRoot.Elements(OdfNamespaces.Manifest + "file-entry")) {
            string? path = (string?)fileEntry.Attribute(OdfNamespaces.Manifest + "full-path");
            if (string.IsNullOrEmpty(path) || path == "/") continue;
            if (_entriesByName.TryGetValue(path!, out OdfPackageEntry? entry)) {
                entry.MediaType = (string?)fileEntry.Attribute(OdfNamespaces.Manifest + "media-type");
            }
        }
    }

    private void RebuildManifest(OdfVersion outputVersion) {
        OdfPackageEntry manifestEntry = GetRequiredEntry("META-INF/manifest.xml");
        XDocument manifest = manifestEntry.GetXml(_loadOptions.MaxXmlCharacters, _loadOptions.MaxXmlDepth);
        XElement root = manifest.Root ?? throw new InvalidDataException("OpenDocument manifest has no root element.");
        root.SetAttributeValue(OdfNamespaces.Manifest + "version", outputVersion.ToToken());

        List<XElement> fileEntries = root.Elements(OdfNamespaces.Manifest + "file-entry").ToList();
        XElement? rootEntry = fileEntries.FirstOrDefault(element => (string?)element.Attribute(OdfNamespaces.Manifest + "full-path") == "/");
        if (rootEntry == null) {
            rootEntry = OdfPackageTemplates.FileEntry("/", MediaType, outputVersion.ToToken());
            root.AddFirst(rootEntry);
        }
        rootEntry.SetAttributeValue(OdfNamespaces.Manifest + "media-type", MediaType);
        rootEntry.SetAttributeValue(OdfNamespaces.Manifest + "version", outputVersion.ToToken());

        var actualPaths = new HashSet<string>(_entries.Where(entry => !entry.IsRemoved).Select(entry => entry.Name), StringComparer.Ordinal);
        var backedDirectories = new HashSet<string>(StringComparer.Ordinal);
        foreach (string actualPath in actualPaths) {
            for (int slash = actualPath.IndexOf('/'); slash >= 0; slash = actualPath.IndexOf('/', slash + 1)) {
                backedDirectories.Add(actualPath.Substring(0, slash + 1));
            }
        }
        foreach (XElement fileEntry in fileEntries) {
            string? path = (string?)fileEntry.Attribute(OdfNamespaces.Manifest + "full-path");
            if (string.IsNullOrEmpty(path) || path == "/") continue;
            bool backedDirectory = path!.EndsWith("/", StringComparison.Ordinal) &&
                backedDirectories.Contains(path);
            if (path == "mimetype" || path == "META-INF/manifest.xml" ||
                !actualPaths.Contains(path) && !backedDirectory) {
                fileEntry.Remove();
            }
        }

        var listed = new Dictionary<string, XElement>(StringComparer.Ordinal);
        foreach (XElement fileEntry in root.Elements(OdfNamespaces.Manifest + "file-entry")) {
            string? path = (string?)fileEntry.Attribute(OdfNamespaces.Manifest + "full-path");
            if (!string.IsNullOrEmpty(path) && !listed.ContainsKey(path!)) listed.Add(path!, fileEntry);
        }
        foreach (OdfPackageEntry entry in _entries.Where(entry => !entry.IsRemoved && entry.Name != "mimetype" && entry.Name != "META-INF/manifest.xml")) {
            if (entry.Name.StartsWith("META-INF/", StringComparison.Ordinal)) continue;
            if (!listed.TryGetValue(entry.Name, out XElement? existing)) {
                existing = OdfPackageTemplates.FileEntry(entry.Name, entry.MediaType ?? GuessMediaType(entry.Name), null);
                root.Add(existing);
                listed.Add(entry.Name, existing);
            } else if (!string.IsNullOrEmpty(entry.MediaType)) {
                existing.SetAttributeValue(OdfNamespaces.Manifest + "media-type", entry.MediaType);
            }
        }
        manifestEntry.MarkDirty();
    }

    private void UpdateXmlVersions(OdfVersion outputVersion) {
        var chartDirectories = new HashSet<string>(_entries.Where(entry => !entry.IsRemoved &&
            entry.Name.EndsWith("/", StringComparison.Ordinal) &&
            entry.MediaType == "application/vnd.oasis.opendocument.chart")
            .Select(entry => entry.Name), StringComparer.Ordinal);
        XDocument manifest = GetXml("META-INF/manifest.xml");
        foreach (XElement fileEntry in manifest.Root!.Elements(OdfNamespaces.Manifest + "file-entry")) {
            if ((string?)fileEntry.Attribute(OdfNamespaces.Manifest + "media-type") !=
                "application/vnd.oasis.opendocument.chart") continue;
            string? path = (string?)fileEntry.Attribute(OdfNamespaces.Manifest + "full-path");
            if (path != null && path.EndsWith("/", StringComparison.Ordinal)) chartDirectories.Add(path);
        }
        IEnumerable<string> chartParts = _entries.Where(entry => !entry.IsRemoved &&
            (entry.Name.EndsWith("/content.xml", StringComparison.Ordinal) ||
             entry.Name.EndsWith("/styles.xml", StringComparison.Ordinal) ||
             entry.Name.EndsWith("/meta.xml", StringComparison.Ordinal) ||
             entry.Name.EndsWith("/settings.xml", StringComparison.Ordinal)) &&
            chartDirectories.Contains(entry.Name.Substring(0, entry.Name.LastIndexOf('/') + 1)))
            .Select(entry => entry.Name);
        foreach (string path in new[] { "content.xml", "styles.xml", "meta.xml", "settings.xml" }.Concat(chartParts)) {
            if (!ContainsEntry(path)) continue;
            XDocument xml = GetXml(path);
            if (xml.Root?.Name.Namespace == OdfNamespaces.Office) {
                xml.Root.SetAttributeValue(OdfNamespaces.Office + "version", outputVersion.ToToken());
                MarkXmlDirty(path);
            }
        }
    }

    private OdfVersion ResolveOutputVersion(OdfCompatibilityProfile profile) {
        switch (profile) {
            case OdfCompatibilityProfile.Odf13: return OdfVersion.V1_3;
            case OdfCompatibilityProfile.PreserveSource: return Version;
            default: return OdfVersion.V1_4;
        }
    }

    private static byte[] ReadEntryBytes(byte[] snapshot, ZipArchiveEntry entry,
        OfficeIMO.Provenance.OfficeProvenanceZip.OfficeProvenanceZipEntryMetadata metadata, long length, long maxBytes) {
        if (length < 0) throw new InvalidDataException($"OpenDocument entry '{entry.FullName}' has negative length metadata.");
        if (length > maxBytes || length > int.MaxValue)
            throw OdfAdmission.Limit(nameof(OdfLoadOptions.MaxEntryUncompressedBytes), Math.Min(maxBytes, int.MaxValue));
        using Stream source = OfficeArchiveSafety.OpenEntryPayload(snapshot, entry, metadata);
        // Keep the eager package store's single exact array allocation; raw range decoding and
        // checksum validation remain canonical shared owners.
        byte[] data = length == 0 ? Array.Empty<byte>() : new byte[(int)length];
        int offset = 0;
        while (offset < data.Length) {
            int read = source.Read(data, offset, Math.Min(81920, data.Length - offset));
            if (read == 0) throw new InvalidDataException($"OpenDocument entry '{entry.FullName}' length changed while reading.");
            offset += read;
        }
        if (source.ReadByte() != -1) throw new InvalidDataException($"OpenDocument entry '{entry.FullName}' exceeds its declared expansion length.");
        OfficeArchiveSafety.ValidateEntryChecksum(data, metadata.Checksum);
        return data;
    }

    internal static bool IsSignaturePath(string path) {
        return string.Equals(path, "META-INF/documentsignatures.xml", StringComparison.Ordinal) ||
            string.Equals(path, "META-INF/macrosignatures.xml", StringComparison.Ordinal);
    }

    internal static bool IsSignatureEntry(string path, byte[] content) {
        if (IsSignaturePath(path)) return true;
        if (!IsSignatureCandidatePath(path)) return false;
        // Producer-specific signature filenames are permitted. Inspect only the XML root;
        // ambiguous content must not be deleted as if it were a signature.
        if (IsPngContent(content, content.Length)) return false;
        try {
            var settings = new System.Xml.XmlReaderSettings {
                DtdProcessing = System.Xml.DtdProcessing.Ignore,
                XmlResolver = null,
                MaxCharactersInDocument = 1024 * 1024
            };
            using var stream = new MemoryStream(content, writable: false);
            using System.Xml.XmlReader reader = System.Xml.XmlReader.Create(stream, settings);
            reader.MoveToContent();
            const string odfSignatureNamespace = "urn:oasis:names:tc:opendocument:xmlns:digitalsignature:1.0";
            const string xmlSignatureNamespace = "http://www.w3.org/2000/09/xmldsig#";
            return reader.LocalName == "document-signatures" && reader.NamespaceURI == odfSignatureNamespace ||
                reader.LocalName == "Signature" && reader.NamespaceURI == xmlSignatureNamespace;
        } catch (System.Xml.XmlException exception) {
            throw new InvalidDataException("An ODF signature-like entry could not be classified safely.", exception);
        }
    }

    internal static bool IsPngContent(byte[] content, int length) => length >= 8 &&
        content[0] == 0x89 && content[1] == (byte)'P' &&
        content[2] == (byte)'N' && content[3] == (byte)'G' && content[4] == 0x0D &&
        content[5] == 0x0A && content[6] == 0x1A && content[7] == 0x0A;

    internal static bool IsSignatureCandidatePath(string path) => IsSignaturePath(path) ||
        path.StartsWith("META-INF/", StringComparison.Ordinal) &&
        path.EndsWith("signatures.xml", StringComparison.OrdinalIgnoreCase);

    private static string GuessMediaType(string path) {
        string extension = Path.GetExtension(path).ToLowerInvariant();
        if (OdfImageFormats.TryGetMediaType(extension, out string imageMediaType)) return imageMediaType;
        switch (extension) {
            case ".xml": return "text/xml";
            default: return string.Empty;
        }
    }

    private static void ValidateNewEntryName(string name) {
        string normalized = OfficeArchiveSafety.NormalizeEntryName(name);
        if (!string.Equals(name, normalized, StringComparison.Ordinal) || OfficeArchiveSafety.IsUnsafePath(normalized)) {
            throw new ArgumentException("Package entry name must be a safe, canonical relative path.", nameof(name));
        }
    }
}
