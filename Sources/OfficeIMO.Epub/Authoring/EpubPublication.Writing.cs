using OfficeIMO.Core.Internal;
using OfficeIMO.Provenance;
using System.Globalization;

namespace OfficeIMO.Epub;

public sealed partial class EpubPublication {
    // Produces a complete bounded ZIP before publication. Unedited imports return their exact original bytes.
    internal EpubWriteResult Write(EpubSaveOptions? options = null, CancellationToken cancellationToken = default) {
        var result = WriteCore(null, options, cancellationToken);
        return new EpubWriteResult(result.Bytes!, result.Report);
    }

    // The caller owns publication and cleanup of the staged stream.
    internal EpubSaveReport WriteStaged(Stream destination, EpubSaveOptions options, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(destination);
        if (!destination.CanWrite || !destination.CanSeek || destination.Position != 0L || destination.Length != 0L)
            throw new ArgumentException("EPUB staging requires an empty seekable destination.", nameof(destination));
        return WriteCore(destination, options, cancellationToken).Report;
    }

    private (byte[]? Bytes, EpubSaveReport Report) WriteCore(Stream? destination, EpubSaveOptions? options,
        CancellationToken cancellationToken) {
        options = EpubSaveOptions.Snapshot(options);
        EpubReaderProfile profile = options.ReaderProfile;
        bool grayscale = options.GrayscaleImages;
        long maxOutput = options.MaxOutputBytes, maxExpanded = options.MaxExpandedBytes;
        int maxEntries = options.MaxEntries;
        bool removeSignatures = options.RemoveInvalidatedSignatures;
        bool compress = options.CompressEntries;
        DateTimeOffset? modifiedAt = options.ModifiedAt;
        cancellationToken.ThrowIfCancellationRequested();
        var entries = new Dictionary<string, byte[]>(_entries, StringComparer.Ordinal);
        string[] newObfuscatedFonts = options.ObfuscateFonts ? FindClearFonts() : Array.Empty<string>();
        bool changed = _changed || modifiedAt.HasValue || newObfuscatedFonts.Length != 0 ||
            profile is EpubReaderProfile.Kobo or EpubReaderProfile.EInkCompact or EpubReaderProfile.EInkLarge;
        bool rewriteArchive = changed || !compress;
        var diagnostics = new List<OfficeDiagnostic>();
        if (rewriteArchive && _originalHasZipSignature) {
            if (!removeSignatures) throw new InvalidOperationException("Edits invalidate the ZIP directory signature. Explicit signature removal is required.");
            diagnostics.Add(new global::OfficeIMO.OfficeDiagnostic("EPUB_WRITE_ZIP_SIGNATURE_REMOVED", global::OfficeIMO.OfficeDiagnosticSeverity.Information, "Invalidated ZIP central-directory signature was removed by explicit policy.", null, "OfficeIMO.Epub"));
        }
        if (changed && _originalEntries.ContainsKey("META-INF/signatures.xml")) {
            if (!removeSignatures) throw new InvalidOperationException("Edits invalidate package signatures. Explicit signature removal is required.");
            entries.Remove("META-INF/signatures.xml");
            diagnostics.Add(new global::OfficeIMO.OfficeDiagnostic("EPUB_WRITE_SIGNATURE_REMOVED", global::OfficeIMO.OfficeDiagnosticSeverity.Information, "Invalidated META-INF/signatures.xml was removed by explicit policy.", "META-INF/signatures.xml", "OfficeIMO.Epub"));
        }
        if (changed && _encryption.Any(item => item.RequiresDecryption)) throw new NotSupportedException("Editing packages with unsupported resource encryption is unavailable.");
        ApplyFontObfuscation(entries, newObfuscatedFonts, cancellationToken);
        if (changed && PackageVersion == "2.0" && Identifier != _originalIdentifier) {
            string path = NavigationPath();
            XDocument ncx = ParseXml(entries[path], _maximumEntryBytes);
            XElement head = ncx.Root?.Element(Ncx + "head") ?? throw new InvalidDataException("NCX has no metadata head.");
            XElement? uid = head.Elements(Ncx + "meta").FirstOrDefault(meta => (string?)meta.Attribute("name") == "dtb:uid");
            if (uid == null) head.Add(new XElement(Ncx + "meta", new XAttribute("name", "dtb:uid"), new XAttribute("content", Identifier)));
            else uid.SetAttributeValue("content", Identifier);
            entries[path] = SerializeXml(ncx, _maximumEntryBytes);
        }
        XDocument package = new XDocument(_package);
        if (changed && PackageVersion == "3.0") {
            XElement metadata = package.Root!.Element(Opf + "metadata")!;
            if (EpubVocabulary.Expand(package.Root, "dcterms:modified") != "http://purl.org/dc/terms/modified")
                throw new InvalidDataException("The dcterms prefix cannot be reassigned when writing modification metadata.");
            XElement[] stamps = metadata.Elements(Opf + "meta").Where(element =>
                EpubVocabulary.Expand(package.Root, (string?)element.Attribute("property") ?? string.Empty) == "http://purl.org/dc/terms/modified" && element.Attribute("refines") == null).ToArray();
            if (stamps.Length > 1) throw new InvalidDataException("Package contains multiple unrefined modification stamps.");
            string value = (modifiedAt ?? _modifiedAt).UtcDateTime.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", CultureInfo.InvariantCulture);
            if (stamps.Length == 0) metadata.Add(new XElement(Opf + "meta", new XAttribute("property", "dcterms:modified"), value));
            else stamps[0].Value = value;
        }
        if (changed || !entries.ContainsKey(PackagePath)) entries[PackagePath] = SerializeXml(package, Math.Min(_maximumMetadataBytes, _maximumEntryBytes), RetainedLimitName(long.MaxValue, metadata: true));
        if (!entries.TryGetValue("mimetype", out byte[]? mimetype) || !mimetype.SequenceEqual(Encoding.ASCII.GetBytes("application/epub+zip")))
            throw new InvalidDataException("Package mimetype must contain exactly application/epub+zip.");
        ApplyReaderProfile(entries, profile, grayscale, maxExpanded, diagnostics, cancellationToken);
        int outputEntryCount = !rewriteArchive && _originalBytes != null ? _originalEntryCount : entries.Count;
        if (outputEntryCount > Math.Min(maxEntries, _maximumEntries)) throw new OfficeLimitExceededException(OfficeLimitOwners.Epub, "MaxEntries", Math.Min(maxEntries, _maximumEntries), message: "Output exceeds MaxEntries or the retained entry-count limit.");
        ValidatePublication(package, entries, diagnostics, cancellationToken, changed);
        if (changed) {
            EnsurePackageBudget(package, entries.Where(entry => entry.Key != PackagePath).Sum(entry => entry.Value.LongLength) - RetainedPayloadBytes);
            entries[PackagePath] = SerializeXml(package, Math.Min(_maximumMetadataBytes, _maximumEntryBytes), RetainedLimitName(long.MaxValue, metadata: true));
        }
        long expanded = 0;
        foreach (var entry in entries) {
            cancellationToken.ThrowIfCancellationRequested();
            if (entry.Value.LongLength > _maximumEntryBytes) throw new OfficeLimitExceededException(OfficeLimitOwners.Epub, "MaxEntryBytes", _maximumEntryBytes, message: "Output resource exceeds the retained entry-byte limit.");
            if (entry.Value.LongLength > maxExpanded - expanded) throw new OfficeLimitExceededException(OfficeLimitOwners.Epub, "MaxExpandedBytes", maxExpanded, message: "Output exceeds MaxExpandedBytes.");
            expanded += entry.Value.LongLength;
        }
        EpubPreflightReport? RunReaderPreflight(long size) {
            if (profile != EpubReaderProfile.SendToKindle) return null;
            var preflight = CheckSendToKindle(entries, size, cancellationToken);
            diagnostics.AddRange(ReaderPreflightDiagnostics(preflight.Checks));
            return preflight;
        }
        if (!rewriteArchive && _originalBytes != null) {
            if (_originalExpandedBytes > maxExpanded) throw new OfficeLimitExceededException(OfficeLimitOwners.Epub, "MaxExpandedBytes", maxExpanded, message: "Output exceeds MaxExpandedBytes.");
            if (_originalBytes.LongLength > maxOutput) throw OfficeIMO.Core.Internal.OfficeOutputLimit.Create("Output exceeds MaxOutputBytes.", maxOutput);
            EpubPreflightReport? readerPreflight = RunReaderPreflight(_originalBytes.LongLength);
            if (destination != null) OfficeStreamWriter.CopyBytes(destination, _originalBytes, cancellationToken);
            return (destination == null ? (byte[])_originalBytes.Clone() : null, new EpubSaveReport(true,
                entries.Keys.OrderBy(path => path, StringComparer.Ordinal).ToArray(), Array.Empty<string>(), Array.Empty<string>(), diagnostics, readerProfile: profile, readerPreflight: readerPreflight));
        }
        OfficeProvenanceZipWriteEntry[] writeEntries = new[] { "mimetype" }
            .Concat(entries.Keys.Where(path => path != "mimetype").OrderBy(path => path, StringComparer.Ordinal))
            .Select(path => new OfficeProvenanceZipWriteEntry(path, entries[path].LongLength, path != "mimetype" && compress,
                new DateTimeOffset(1980, 1, 1, 0, 0, 0, TimeSpan.Zero), 0, 0,
                Array.Empty<byte>(), Array.Empty<byte>(), Array.Empty<byte>(), () => new MemoryStream(entries[path], false))).ToArray();
        byte[]? output = null;
        if (destination == null)
            output = OfficeProvenanceZipWriter.Write(writeEntries, maxExpanded, maximumOutputBytes: maxOutput, cancellationToken: cancellationToken);
        else
            OfficeProvenanceZipWriter.WriteTo(destination, writeEntries, maxExpanded, maxOutput, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        string[] preserved = entries.Where(pair => _originalEntries.TryGetValue(pair.Key, out byte[]? original) && original.SequenceEqual(pair.Value))
            .Select(pair => pair.Key).OrderBy(path => path, StringComparer.Ordinal).ToArray();
        string[] regenerated = entries.Keys.Except(preserved, StringComparer.Ordinal).OrderBy(path => path, StringComparer.Ordinal).ToArray();
        string[] removed = _originalEntries.Keys.Except(entries.Keys, StringComparer.Ordinal).OrderBy(path => path, StringComparer.Ordinal).ToArray();
        var renamed = _entryOrigins.Where(pair => pair.Key != pair.Value && entries.ContainsKey(pair.Key))
            .ToDictionary(pair => pair.Value, pair => pair.Key, StringComparer.Ordinal);
        // A newly added resource can occupy a vacated original path. Omission evidence follows
        // the original identity, while RemovedEntries continues to describe physical paths.
        var retainedOrigins = new HashSet<string>(_entryOrigins.Where(pair => entries.ContainsKey(pair.Key)).Select(pair => pair.Value), StringComparer.Ordinal);
        var merged = _mergedEntryOrigins.Where(pair => entries.ContainsKey(pair.Key))
            .SelectMany(pair => pair.Value.Select(origin => new KeyValuePair<string, string>(origin, pair.Key)))
            .ToDictionary(pair => pair.Key, pair => pair.Value, StringComparer.Ordinal);
        retainedOrigins.UnionWith(merged.Keys);
        foreach (string path in _originalEntries.Keys.Except(retainedOrigins, StringComparer.Ordinal)
            .Where(path => path != "META-INF/signatures.xml").OrderBy(path => path, StringComparer.Ordinal)) diagnostics.Add(new global::OfficeIMO.OfficeDiagnostic(
            "EPUB_WRITE_ENTRY_REMOVED",
            global::OfficeIMO.OfficeDiagnosticSeverity.Information,
            "Original entry was explicitly removed by editing.",
            path,
            "OfficeIMO.Epub"));
        EpubPreflightReport? finalPreflight = RunReaderPreflight(output?.LongLength ?? destination!.Length);
        var report = new EpubSaveReport(false, preserved, regenerated, removed, diagnostics, renamed, merged, profile, finalPreflight);
        if (options.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
        return (output, report);
    }

    /// <summary>Saves the publication back to the file it was opened from.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>The entries written, kept and removed.</returns>
    public EpubSaveReport Save(EpubSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        Save(FilePath ?? throw new InvalidOperationException("The publication has no associated file. Pass a path or a stream."), options, cancellationToken);

    /// <summary>Asynchronously saves the publication back to the file it was opened from.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>The entries written, kept and removed.</returns>
    public Task<EpubSaveReport> SaveAsync(EpubSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        SaveAsync(FilePath ?? throw new InvalidOperationException("The publication has no associated file. Pass a path or a stream."), options, cancellationToken);

    /// <summary>Returns the publication as EPUB bytes.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the encoding.</param>
    public byte[] ToBytes(EpubSaveOptions? options = null, CancellationToken cancellationToken = default) {
        if (options?.OnReport is { } onReport) return OfficeReportDelivery.Bytes(onReport, output => Save(output, options, cancellationToken));
        return Write(options, cancellationToken).Bytes;
    }

    /// <summary>Atomically saves a completed artifact to a file, preserving an existing destination on validation/cancellation failure.</summary>
    public EpubSaveReport Save(string path, EpubSaveOptions? options = null, CancellationToken cancellationToken = default) {
        OfficeIMO.Core.Internal.OfficeDestinationFormat.RequireExtension(path, "EPUB", new[] { ".epub" });
        options = EpubSaveOptions.Snapshot(options);
        EpubSaveOptions.ValidateReaderOutputPath(path, options.ReaderProfile, options.GrayscaleImages);
        string fullPath = Path.GetFullPath(path);
        EpubWriteResult result = Write(options, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        OfficeOutputBytes.ToPath(fullPath, result.Bytes, options, cancellationToken, requireAtomicReplacement: true);
        FilePath = fullPath;
        return (EpubSaveReport)result.Report.WithOutputPath(fullPath);
    }
    /// <summary>Writes a staged complete artifact to a caller-owned stream. Seekable streams are replaced and rewound.</summary>
    public EpubSaveReport Save(Stream stream, EpubSaveOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        EpubWriteResult result = Write(options, cancellationToken);
        OfficeStreamWriter.WriteAllBytes(stream, result.Bytes, cancellationToken);
        return result.Report;
    }
    /// <summary>Asynchronously atomically saves a completed artifact to a file.</summary>
    public async Task<EpubSaveReport> SaveAsync(string path, EpubSaveOptions? options = null, CancellationToken cancellationToken = default) {
        OfficeIMO.Core.Internal.OfficeDestinationFormat.RequireExtension(path, "EPUB", new[] { ".epub" });
        options = EpubSaveOptions.Snapshot(options);
        EpubSaveOptions.ValidateReaderOutputPath(path, options.ReaderProfile, options.GrayscaleImages);
        string fullPath = Path.GetFullPath(path);
        EpubWriteResult result = Write(options, cancellationToken);
        await OfficeOutputBytes.ToPathAsync(fullPath, result.Bytes, options, cancellationToken, requireAtomicReplacement: true).ConfigureAwait(false);
        FilePath = fullPath;
        return (EpubSaveReport)result.Report.WithOutputPath(fullPath);
    }
    /// <summary>Asynchronously writes a staged artifact without closing the destination stream.</summary>
    public async Task<EpubSaveReport> SaveAsync(Stream stream, EpubSaveOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        EpubWriteResult result = Write(options, cancellationToken);
        await OfficeStreamWriter.WriteAllBytesAsync(stream, result.Bytes, cancellationToken).ConfigureAwait(false);
        return result.Report;
    }
}
