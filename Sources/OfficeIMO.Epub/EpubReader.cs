namespace OfficeIMO.Epub;

using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.IO;

/// <summary>
/// Standards-based EPUB extractor using container/OPF/spine/navigation metadata.
/// </summary>
internal static partial class EpubReader {
    /// <summary>
    /// Reads an EPUB document from disk.
    /// </summary>
    public static EpubDocument Read(string epubPath, EpubLoadOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        ArgumentNullException.ThrowIfNull(epubPath);
        if (epubPath.Length == 0) throw new ArgumentException("EPUB path cannot be empty.", nameof(epubPath));
        if (!File.Exists(epubPath)) throw new FileNotFoundException($"EPUB file '{epubPath}' doesn't exist.", epubPath);

        using var stable = OfficeStableFileRead.TryOpen(epubPath);
        if (stable is not null) return Read(stable, options, cancellationToken);
        using var fs = new FileStream(epubPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        return Read(fs, options, cancellationToken);
    }

    /// <summary>
    /// Reads an EPUB document from a stream.
    /// </summary>
    public static EpubDocument Read(Stream epubStream, EpubLoadOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(epubStream);
        if (!epubStream.CanRead) throw new IOException("EPUB stream must be readable.");

        EpubLoadOptions effective = Normalize(options);
        try {
            if (epubStream.CanSeek) EnsurePackageLength(epubStream.Length, effective);
            byte[] bytes = OfficeStreamReader.ReadAllBytes(epubStream, cancellationToken, effective.MaxInputBytes);
            return ReadBytes(bytes, effective, cancellationToken).AttachPackage(bytes, effective);
        } catch (InvalidDataException exception) when (OfficeStreamReader.IsSizeLimitException(exception)) {
            throw PackageLimit("epub.package.size-limit", nameof(EpubLoadOptions.MaxInputBytes), effective.MaxInputBytes, null,
                exception.Message, exception);
        }
    }

    internal static async Task<EpubDocument> ReadAsync(
        Stream epubStream,
        EpubLoadOptions? options,
        CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(epubStream);
        if (!epubStream.CanRead) throw new IOException("EPUB stream must be readable.");

        EpubLoadOptions effective = Normalize(options);
        try {
            byte[] bytes = await OfficeStreamReader.ReadAllBytesAsync(
                epubStream,
                cancellationToken,
                effective.MaxInputBytes).ConfigureAwait(false);
            cancellationToken.ThrowIfCancellationRequested();
            return ReadBytes(bytes, effective, cancellationToken).AttachPackage(bytes, effective);
        } catch (InvalidDataException exception) when (OfficeStreamReader.IsSizeLimitException(exception)) {
            throw PackageLimit("epub.package.size-limit", nameof(EpubLoadOptions.MaxInputBytes), effective.MaxInputBytes, null,
                exception.Message, exception);
        }
    }

    internal static EpubDocument ReadBytes(
        byte[] bytes,
        EpubLoadOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(bytes);
        cancellationToken.ThrowIfCancellationRequested();
        EpubLoadOptions effective = Normalize(options);
        using var stream = new MemoryStream(bytes, writable: false);
        return ReadArchiveBounded(stream, effective, cancellationToken);
    }

    private static EpubDocument ReadArchiveBounded(Stream stream, EpubLoadOptions effective,
        CancellationToken cancellationToken) {
        EnsurePackageLength(stream.Length, effective);

        try {
            return ReadArchive(stream, effective, cancellationToken);
        } catch (InvalidDataException exception) {
            throw InvalidPackage("epub.archive.invalid", "EPUB container is not a readable ZIP archive.", exception);
        }
    }

    private static void EnsurePackageLength(long length, EpubLoadOptions effective) {
        if (length > effective.MaxInputBytes) {
            throw PackageLimit("epub.package.size-limit", nameof(EpubLoadOptions.MaxInputBytes), effective.MaxInputBytes, length,
                $"EPUB package size {length} exceeds MaxInputBytes ({effective.MaxInputBytes}).");
        }

        if (length > int.MaxValue) {
            throw PackageLimit("epub.package.size-limit", nameof(EpubLoadOptions.MaxInputBytes), int.MaxValue, length,
                $"EPUB package size {length} exceeds the supported package size.");
        }
    }

    private static EpubDocument ReadArchive(
        Stream epubStream,
        EpubLoadOptions effective,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        var diagnostics = new EpubDiagnosticCollector();

        using var archive = new ZipArchive(epubStream, ZipArchiveMode.Read, leaveOpen: true);
        Dictionary<string, ZipArchiveEntry> entryIndex = BuildEntryIndex(archive, effective, diagnostics, cancellationToken);
        EpubPackage? package = TryReadPackage(entryIndex, effective, diagnostics, out IReadOnlyList<EpubRootfile> rootfiles, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        // A damaged book still yields its chapters, but a ZIP with no sign of EPUB at all, such as a Word file, is another format.
        if (package == null && !entryIndex.ContainsKey("META-INF/container.xml") && !HasEpubMimetype(entryIndex)) {
            throw InvalidPackage("epub.package.missing", "The file is not an EPUB: it has no EPUB mimetype entry, container or package document.");
        }
        IReadOnlyList<EpubEncryptionInfo> encryption = ReadEncryption(entryIndex, effective, diagnostics, cancellationToken);
        EpubSignatureInfo signatures = ReadSignatures(entryIndex, effective, diagnostics, cancellationToken);
        Dictionary<string, EpubEncryptionInfo> encryptionByPath = encryption
            .GroupBy(static item => item.Path, StringComparer.Ordinal)
            .ToDictionary(static group => group.Key, static group => group.First(), StringComparer.Ordinal);
        EpubNavigationResult navigation = ReadNavigation(entryIndex, package, effective, diagnostics, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        List<ChapterCandidate> candidates = BuildChapterCandidates(entryIndex, package, effective, diagnostics, cancellationToken, out EpubReadSummary readSummary);

        var chapters = new List<EpubChapter>();
        int emitted = 0;
        long totalRawHtmlBytes = 0;
        long totalTextCharacters = 0;
        var remainingPositions = candidates.GroupBy(candidate => candidate.Path, StringComparer.Ordinal)
            .ToDictionary(group => group.Key, group => group.Count(), StringComparer.Ordinal);
        var parsedEntries = new Dictionary<string, ParsedChapterEntry>(StringComparer.Ordinal);
        var emittedPositions = new Dictionary<string, int>(StringComparer.Ordinal);
        long repeatedBytes = 0;

        foreach (var candidate in candidates) {
            cancellationToken.ThrowIfCancellationRequested();
            if (emitted >= effective.MaxChapters) {
                diagnostics.Warning("epub.chapter.count-limit",
                    $"Chapter extraction stopped at MaxChapters ({effective.MaxChapters}); selected reading positions remain unprocessed.",
                    candidate.Path);
                break;
            }
            if (effective.MaxChapterBytes.HasValue && candidate.Entry.Length > effective.MaxChapterBytes.Value) {
                string path = candidate.Path;
                diagnostics.Warning(
                    "epub.chapter.size-limit",
                    $"Skipped chapter '{path}' because size {candidate.Entry.Length} exceeds MaxChapterBytes ({effective.MaxChapterBytes.Value}).",
                    path);
                continue;
            }

            string normalizedPath = candidate.Path;
            // A book may return to a chapter, but a spine of a few bytes per entry must not expand one chapter into
            // thousands of rendered ones. When exports get the markup, positions after the second add up to no more of
            // it than one chapter may hold. Text-only positions share one string and cost nothing to keep.
            emittedPositions.TryGetValue(normalizedPath, out int earlierPositions);
            long addedRepeat = earlierPositions >= 2 && effective.IncludeRawHtml
                && candidate.Entry.Length <= effective.MaxTotalRawHtmlBytes - totalRawHtmlBytes ? candidate.Entry.Length : 0;
            if (addedRepeat > effective.MaxChapterBytes - repeatedBytes) {
                diagnostics.Warning(
                    "epub.chapter.size-limit",
                    $"Skipped further repeats of chapter '{normalizedPath}' because repeated chapters exceed MaxChapterBytes ({effective.MaxChapterBytes}) in total.",
                    normalizedPath);
                continue;
            }
            encryptionByPath.TryGetValue(normalizedPath, out EpubEncryptionInfo? chapterEncryption);
            if (chapterEncryption?.RequiresDecryption == true) {
                diagnostics.Warning(
                    "epub.chapter.encrypted",
                    $"Skipped encrypted chapter '{normalizedPath}' because its algorithm is not supported.",
                    normalizedPath);
                continue;
            }

            if (!parsedEntries.TryGetValue(normalizedPath, out ParsedChapterEntry? parsed)) {
                parsed = ParseChapterEntry(candidate, effective,
                    candidate.Entry.Length <= effective.MaxTotalRawHtmlBytes - totalRawHtmlBytes, cancellationToken);
                if (remainingPositions[normalizedPath] > 1) parsedEntries.Add(normalizedPath, parsed);
            }
            if (--remainingPositions[normalizedPath] == 0) parsedEntries.Remove(normalizedPath);
            if (parsed.ErrorCode != null) {
                diagnostics.Warning(parsed.ErrorCode, parsed.ErrorMessage!, normalizedPath);
                continue;
            }
            ChapterMarkupInfo chapterMarkup = parsed.Markup;

            string text = chapterMarkup.Text;
            if (text.Length > effective.MaxTotalTextCharacters - totalTextCharacters) {
                diagnostics.Warning("epub.chapter.text-total-limit",
                    $"Chapter extraction stopped before '{normalizedPath}' at MaxTotalTextCharacters ({effective.MaxTotalTextCharacters}).",
                    normalizedPath);
                break;
            }
            totalTextCharacters += text.Length;
            bool hasStructuredContent = chapterMarkup.HasStructuredContent;
            string? retainedHtml = null;
            if (effective.IncludeRawHtml) {
                if (candidate.Entry.Length > effective.MaxTotalRawHtmlBytes - totalRawHtmlBytes) {
                    diagnostics.Warning(
                        "epub.chapter.raw-html-total-limit",
                        $"Did not retain raw HTML for chapter '{normalizedPath}' because MaxTotalRawHtmlBytes ({effective.MaxTotalRawHtmlBytes}) was reached.",
                        normalizedPath);
                } else {
                    retainedHtml = parsed.Html;
                    totalRawHtmlBytes += candidate.Entry.Length;
                }
            }
            emitted++;
            emittedPositions[normalizedPath] = earlierPositions + 1;
            repeatedBytes += addedRepeat;
            string? title = ResolveChapterTitle(chapterMarkup, navigation.TitleMap, candidate.PrimaryResourcePath ?? normalizedPath, normalizedPath);

            chapters.Add(new EpubChapter {
                Order = emitted,
                Path = normalizedPath,
                ManifestId = candidate.ManifestId,
                MediaType = candidate.MediaType,
                SpineIndex = candidate.SpineIndex,
                IsLinear = candidate.IsLinear,
                RenditionLayout = candidate.RenditionLayout,
                Encryption = chapterEncryption,
                Title = title,
                BaseHref = chapterMarkup.BaseHref,
                Text = text,
                HasStructuredContent = hasStructuredContent,
                Html = retainedHtml
            });
        }

        IReadOnlyList<EpubResource> resources = BuildResources(
            entryIndex,
            package,
            encryptionByPath,
            effective,
            diagnostics,
            cancellationToken);

        readSummary.ExtractedChapterCount = chapters.Count;

        if (package?.RenditionLayout == EpubRenditionLayout.PrePaginated || chapters.Any(static chapter => chapter.IsFixedLayout)) {
            diagnostics.Warning(
                "epub.layout.fixed",
                "Fixed-layout EPUB content was detected. Text and structure are extracted, but page geometry is not reproduced.",
                package?.OpfPath);
        }

        return new EpubDocument {
            Title = ResolveDocumentTitle(package, chapters),
            Identifier = package?.Identifier,
            Language = package?.Language,
            Creator = package?.Creator,
            OpfPath = package?.OpfPath,
            PackageVersion = package?.PackageVersion,
            UniqueIdentifierId = package?.UniqueIdentifierId,
            RenditionLayout = package?.RenditionLayout,
            Rootfiles = rootfiles,
            Metadata = package?.Metadata.ToArray() ?? Array.Empty<EpubMetadataEntry>(),
            TableOfContents = navigation.TableOfContents.ToArray(),
            PageList = navigation.PageList.ToArray(),
            Landmarks = navigation.Landmarks.ToArray(),
            Chapters = chapters.ToArray(),
            ReadSummary = readSummary,
            Resources = resources.ToArray(),
            Encryption = encryption.ToArray(),
            Signatures = signatures,
            Diagnostics = diagnostics.Items,
            Warnings = diagnostics.WarningMessages
        };
    }

    private static IReadOnlyList<EpubResource> BuildResources(
        IReadOnlyDictionary<string, ZipArchiveEntry> entryIndex,
        EpubPackage? package,
        IReadOnlyDictionary<string, EpubEncryptionInfo> encryptionByPath,
        EpubLoadOptions options,
        EpubDiagnosticCollector diagnostics,
        CancellationToken cancellationToken) {
        if (package == null || package.Manifest.Count == 0) return Array.Empty<EpubResource>();
        var resources = new List<EpubResource>(Math.Min(package.Manifest.Count, options.MaxResources));
        long totalPayloadBytes = 0;
        IEnumerable<ManifestItem> items = package.Manifest.Values;
        if (options.DeterministicOrder) items = items.OrderBy(static item => item.FullPath, StringComparer.Ordinal);
        foreach (ManifestItem item in items) {
            cancellationToken.ThrowIfCancellationRequested();
            if (resources.Count >= options.MaxResources) {
                diagnostics.Warning(
                    "epub.resource.count-limit",
                    $"EPUB manifest resources were truncated at MaxResources ({options.MaxResources}).",
                    package.OpfPath);
                break;
            }
            if (item.IsRemote) {
                diagnostics.Info(
                    "epub.resource.remote",
                    $"Remote EPUB resource '{item.RemoteUri}' is retained as metadata and is not fetched.",
                    item.RemoteUri);
                resources.Add(new EpubResource {
                    Id = item.Id,
                    Path = item.RemoteUri ?? item.Href,
                    Href = item.Href,
                    MediaType = item.MediaType,
                    Properties = item.Properties,
                    IsRemote = true,
                    RemoteUri = item.RemoteUri,
                    Length = 0
                });
                continue;
            }
            if (!entryIndex.TryGetValue(item.FullPath, out ZipArchiveEntry? entry)) {
                diagnostics.Warning(
                    "epub.resource.missing",
                    $"EPUB manifest resource '{item.FullPath}' was not found in archive.",
                    item.FullPath,
                    item.MediaType);
                continue;
            }

            encryptionByPath.TryGetValue(item.FullPath, out EpubEncryptionInfo? resourceEncryption);
            byte[]? data = null;
            if (options.IncludeResourceData
                && (options.ResourceDataFilter == null || options.ResourceDataFilter(item.FullPath, item.MediaType))) {
                if (resourceEncryption?.RequiresDecryption == true) {
                    diagnostics.Warning(
                        "epub.resource.encrypted",
                        $"Skipped encrypted payload for EPUB resource '{item.FullPath}' because its algorithm is not supported.",
                        item.FullPath);
                } else if (entry.Length > options.MaxResourceBytes) {
                    diagnostics.Warning(
                        "epub.resource.size-limit",
                        $"Skipped payload for EPUB resource '{item.FullPath}' because size {entry.Length} exceeds MaxResourceBytes ({options.MaxResourceBytes}).",
                        item.FullPath);
                } else if (entry.Length > options.MaxTotalResourceBytes - totalPayloadBytes) {
                    diagnostics.Warning(
                        "epub.resource.total-size-limit",
                        $"Skipped payload for EPUB resource '{item.FullPath}' because MaxTotalResourceBytes ({options.MaxTotalResourceBytes}) was reached.",
                        item.FullPath);
                } else {
                    data = ReadEntryBytes(entry, options.MaxResourceBytes, nameof(options.MaxResourceBytes), cancellationToken);
                    totalPayloadBytes = checked(totalPayloadBytes + data.LongLength);
                    if (resourceEncryption?.IsFontObfuscation == true) {
                        if (EpubFontObfuscation.TryTransform(data, resourceEncryption.Kind, package.ObfuscationIdentifier,
                            out byte[] deobfuscated, out string? error)) {
                            data = deobfuscated;
                            diagnostics.Info(
                                "epub.encryption.font-deobfuscated",
                                $"Removed recognized EPUB font obfuscation from resource '{item.FullPath}'.",
                                item.FullPath);
                        } else {
                            data = null;
                            diagnostics.Warning(
                                "epub.encryption.font-key-unavailable",
                                $"Skipped obfuscated font payload for EPUB resource '{item.FullPath}': {error}",
                                item.FullPath);
                        }
                    }
                }
            }
            resources.Add(new EpubResource {
                Id = item.Id,
                Path = item.FullPath,
                Href = item.Href,
                MediaType = item.MediaType,
                Properties = item.Properties,
                Length = entry.Length,
                Encryption = resourceEncryption,
                WasDeobfuscated = data != null && resourceEncryption?.IsFontObfuscation == true,
                Bytes = data
            });
        }
        return resources;
    }

    private static bool HasEpubMimetype(Dictionary<string, ZipArchiveEntry> entryIndex) {
        if (!entryIndex.TryGetValue("mimetype", out ZipArchiveEntry? entry) || entry.Length > 64) return false;
        using Stream stream = entry.Open();
        var buffer = new byte[64];
        int length = 0, read;
        while (length < buffer.Length && (read = stream.Read(buffer, length, buffer.Length - length)) > 0) length += read;
        return System.Text.Encoding.ASCII.GetString(buffer, 0, length).Trim() == "application/epub+zip";
    }
}
