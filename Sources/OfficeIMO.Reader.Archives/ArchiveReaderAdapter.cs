using System.Globalization;
using OfficeIMO.Archives;

namespace OfficeIMO.Reader.Archives;

/// <summary>
/// Archive ingestion adapter for <see cref="OfficeDocumentReader"/>: ZIP, 7z, Microsoft Cabinet, TAR plain or compressed,
/// single compressed files and, when enabled, Windows Installer packages. Nested archives of any of these kinds are read
/// through the same path and limits.
/// </summary>
internal static partial class ArchiveReaderAdapter {
    private static readonly HashSet<string> TextLikeExtensions = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
        ".txt", ".log", ".csv", ".tsv", ".json", ".jsonc", ".json5", ".xml", ".yml", ".yaml", ".md", ".markdown"
    };

    private static readonly HashSet<string> ArchiveExtensions = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
        ".zip", ".7z", ".rar", ".cab", ".tar", ".tgz", ".gz", ".tzst", ".zst", ".txz", ".xz", ".tlz", ".lz", ".lz4", ".bz2", ".br", ".tbz", ".tbz2", ".z", ".taz", ".a", ".ar", ".deb", ".rpm", ".xar", ".pkg", ".mpkg", ".xip", ".cpio", ".iso", ".wim"
    };

    /// <summary>Reads supported files from an archive and emits normalized chunks.</summary>
    public static IEnumerable<ReaderChunk> Read(string zipPath, ReaderOptions? readerOptions = null, ArchiveTraversalOptions? zipOptions = null, CancellationToken cancellationToken = default) {
        return Read(zipPath, readerOptions, zipOptions, readerArchiveOptions: null, cancellationToken);
    }

    /// <summary>Reads supported files from an archive and emits normalized chunks, with bounded nested archive traversal.</summary>
    public static IEnumerable<ReaderChunk> Read(
        string zipPath,
        ReaderOptions? readerOptions,
        ArchiveTraversalOptions? zipOptions,
        ReaderArchiveOptions? readerArchiveOptions,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(zipPath);
        if (zipPath.Length == 0) throw new ArgumentException("Archive path cannot be empty.", nameof(zipPath));
        if (!File.Exists(zipPath)) throw new FileNotFoundException($"Archive file '{zipPath}' doesn't exist.", zipPath);

        var effectiveReaderOptions = readerOptions ?? new ReaderOptions();
        ReaderInputLimits.EnforceFileSize(zipPath, effectiveReaderOptions.MaxInputBytes);
        using var archiveStream = new FileStream(zipPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        foreach (var chunk in ReadFile(zipPath, archiveStream, effectiveReaderOptions, zipOptions ?? new ArchiveTraversalOptions(),
                     Normalize(readerArchiveOptions), cancellationToken)) {
            yield return chunk;
        }
    }

    // The archive is read in place, without a copy: only its directory and the selected members are read. Other
    // processes may keep reading or writing the file, so a change in its length or write time during the read fails it.
    private static IEnumerable<ReaderChunk> ReadFile(string zipPath, Stream archiveStream, ReaderOptions effectiveReaderOptions,
        ArchiveTraversalOptions effectiveZipOptions, ReaderArchiveOptions archiveOptions, CancellationToken cancellationToken) {
        ReaderInputLimits.EnforceSeekableStreamSize(archiveStream, InputLimit(effectiveReaderOptions, archiveOptions));
        long length = archiveStream.Length;
        DateTime lastWrite = File.GetLastWriteTimeUtc(zipPath);
        ReaderSource source = ReaderSource.FromPath(zipPath, computeHash: false, cancellationToken).AsContainer();
        // The hash of this read, when it is known. Otherwise the opened archive gives it.
        if (effectiveReaderOptions.ComputeHashes) source.SourceHash = ReaderReadScope.KnownHash(zipPath);
        source.Measure(archiveStream, effectiveReaderOptions.ComputeHashes, cancellationToken);
        var context = new ReadContext(source, effectiveReaderOptions, effectiveZipOptions, archiveOptions, cancellationToken) {
            // The source path is resolved through symbolic links; format selection and member names use the name supplied.
            TopLevelName = Path.GetFileName(zipPath)
        };
        foreach (var chunk in ReadContainer(archiveStream, source.Path, nestedDepth: 0,
                     OperationBudget(archiveOptions), context)) {
            ThrowIfChanged(zipPath, archiveStream, length, lastWrite);
            yield return chunk;
        }
        ThrowIfChanged(zipPath, archiveStream, length, lastWrite);
        if (context.PublishSkippedMembers() is { } skipped) yield return skipped;
    }

    private static void ThrowIfChanged(string path, Stream stream, long length, DateTime lastWrite) {
        if (stream.Length != length || File.GetLastWriteTimeUtc(path) != lastWrite)
            throw new IOException($"Archive file '{path}' changed while it was being read.");
    }

    /// <summary>Reads supported files from an archive stream and emits normalized chunks.</summary>
    public static IEnumerable<ReaderChunk> Read(
        Stream zipStream,
        string? sourceName = null,
        ReaderOptions? readerOptions = null,
        ArchiveTraversalOptions? zipOptions = null,
        CancellationToken cancellationToken = default) {
        return Read(zipStream, sourceName, readerOptions, zipOptions, readerArchiveOptions: null, cancellationToken);
    }

    /// <summary>Reads supported files from an archive stream and emits normalized chunks, with bounded nested archive traversal.</summary>
    public static IEnumerable<ReaderChunk> Read(
        Stream zipStream,
        string? sourceName,
        ReaderOptions? readerOptions,
        ArchiveTraversalOptions? zipOptions,
        ReaderArchiveOptions? readerArchiveOptions,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(zipStream);
        if (!zipStream.CanRead) throw new ArgumentException("Archive stream must be readable.", nameof(zipStream));

        var effectiveReaderOptions = readerOptions ?? new ReaderOptions();
        var effectiveZipOptions = zipOptions ?? new ArchiveTraversalOptions();
        ReaderArchiveOptions archiveOptions = Normalize(readerArchiveOptions);
        if (effectiveReaderOptions.LocalPath is { } localPath && localPath == sourceName) {
            foreach (var chunk in ReadFile(localPath, zipStream, effectiveReaderOptions, effectiveZipOptions, archiveOptions, cancellationToken)) {
                yield return chunk;
            }
            yield break;
        }
        var archiveStream = ReaderInputLimits.EnsureSeekableReadStream(zipStream, InputLimit(effectiveReaderOptions, archiveOptions), out var ownsArchiveStream,
            cancellationToken);
        try {
            var source = ReaderSource.FromStream(archiveStream, sourceName, "archive.zip", effectiveReaderOptions,
                effectiveReaderOptions.ComputeHashes, cancellationToken);
            var context = new ReadContext(source, effectiveReaderOptions, effectiveZipOptions, archiveOptions, cancellationToken);
            foreach (var chunk in ReadContainer(archiveStream, source.Path, nestedDepth: 0,
                         OperationBudget(archiveOptions), context)) {
                yield return chunk;
            }
            if (context.PublishSkippedMembers() is { } skipped) yield return skipped;
        } finally {
            if (ownsArchiveStream) archiveStream.Dispose();
        }
    }

    // The budget of the archive whose member is being read, for archives met again inside an email or document there.
    private static readonly AsyncLocal<ArchiveOperationBudget?> OuterBudget = new();

    private static ArchiveOperationBudget OperationBudget(ReaderArchiveOptions options) =>
        options.OperationBudget ?? OuterBudget.Value?.CreateNested() ?? new ArchiveOperationBudget();

    private static OfficeDocumentReadResult ReadMemberDocument(Stream content, string entryName, string virtualPath, ArchiveOperationBudget budget,
        ReadContext context) {
        ArchiveOperationBudget? previous = OuterBudget.Value;
        OuterBudget.Value = budget;
        try {
            return ReaderNestedContent.ReadDocumentInContainer(content, entryName, virtualPath, context.ReaderOptions, context.Token);
        } finally {
            OuterBudget.Value = previous;
        }
    }

    private static long InputLimit(ReaderOptions readerOptions, ReaderArchiveOptions archiveOptions) {
        long maximumArchiveBytes = Math.Max(1, archiveOptions.MaxInputBytes);
        return readerOptions.MaxInputBytes.HasValue ? Math.Min(readerOptions.MaxInputBytes.Value, maximumArchiveBytes) : maximumArchiveBytes;
    }

    /// <summary>Reads one container from a seekable snapshot, choosing the format from its content or an explicit Brotli source name.</summary>
    private static IEnumerable<ReaderChunk> ReadContainer(Stream source, string archivePath, int nestedDepth, ArchiveOperationBudget budget,
        ReadContext context) {
        context.Token.ThrowIfCancellationRequested();
        ArchiveFormatKind? named = StreamCodecs.FormatFromSourceName(SourceName(archivePath, nestedDepth, context));
        ArchiveFormatKind? format = named is ArchiveFormatKind.Brotli or ArchiveFormatKind.TarBrotli
            ? named : DetectFormat(source, context.Token);
        switch (format) {
            case ArchiveFormatKind.Tar:
            case ArchiveFormatKind.TarGZip:
            case ArchiveFormatKind.TarZstandard:
            case ArchiveFormatKind.TarXz:
            case ArchiveFormatKind.TarLzip:
            case ArchiveFormatKind.TarLz4:
            case ArchiveFormatKind.TarBZip2:
            case ArchiveFormatKind.TarBrotli:
            case ArchiveFormatKind.TarUnixCompress:
            case ArchiveFormatKind.GZip:
            case ArchiveFormatKind.Zstandard:
            case ArchiveFormatKind.Xz:
            case ArchiveFormatKind.Lzip:
            case ArchiveFormatKind.Lz4:
            case ArchiveFormatKind.BZip2:
            case ArchiveFormatKind.Brotli:
            case ArchiveFormatKind.UnixCompress:
            case ArchiveFormatKind.SevenZip:
            case ArchiveFormatKind.Rar5:
            case ArchiveFormatKind.RarLegacy:
            case ArchiveFormatKind.Cab:
            case ArchiveFormatKind.Ar:
            case ArchiveFormatKind.Cpio:
            case ArchiveFormatKind.Iso9660:
            case ArchiveFormatKind.Rpm:
            case ArchiveFormatKind.Wim:
            case ArchiveFormatKind.Xar:
                return ReadInspected(source, format.Value, archivePath, nestedDepth, budget, context);
            case ArchiveFormatKind.Msi:
                return context.Archive.ReadInstallerPackages
                    ? ReadInspected(source, ArchiveFormatKind.Msi, archivePath, nestedDepth, budget, context)
                    : new[] {
                        BuildWarningChunk(context.Source, archivePath, string.Empty, context.Warnings.Next(),
                            "Skipped Windows Installer package because ReadInstallerPackages is disabled.", context.ReaderOptions.ComputeHashes,
                            sourceLengthBytes: source.Length)
                    };
            default:
                // ZIP, and anything unrecognized: ZIP validation reports why the input is not a readable archive.
                return ReadZip(source, archivePath, nestedDepth, budget, context);
        }
    }

    private static ArchiveFormatKind? DetectFormat(Stream source, CancellationToken token) {
        try {
            return ArchiveExtractor.Detect(source, token);
        } catch (NotSupportedException) {
            return null;
        }
    }

    private static IEnumerable<ReaderChunk> ReadZip(Stream source, string archivePath, int nestedDepth, ArchiveOperationBudget budget,
        ReadContext context) {
        using var archive = OpenInspection(source, InspectionOptions(context.Archive, budget), nestedDepth, context.Token);
        context.SelectUnknownMembers(archivePath, archive.Entries.Where(entry => entry.Kind == ArchiveEntryKind.File), static entry => entry.Path, budget);
        ArchiveTraversalOptions policy = context.Traversal;
        var traversal = archive.Traverse(new ArchiveTraversalOptions {
            MaxSelectedEntryCount = policy.MaxSelectedEntryCount, MaxDiagnostics = policy.MaxDiagnostics, MaxPathDepth = policy.MaxPathDepth,
            MaxExpandedBytes = policy.MaxExpandedBytes, MaxEntryBytes = policy.MaxEntryBytes, MaxCompressionRatio = policy.MaxCompressionRatio,
            DeterministicOrder = policy.DeterministicOrder,
            IncludeFile = name => context.Includes(archivePath, name) && SelectMember(archivePath, name, context)
        }, context.Token);
        foreach (ArchiveDiagnostic diagnostic in traversal.Diagnostics) {
            context.Token.ThrowIfCancellationRequested();
            yield return BuildWarningChunk(context.Source, archivePath, diagnostic.EntryPath ?? string.Empty, context.Warnings.Next(),
                diagnostic.Message, context.ReaderOptions.ComputeHashes);
        }

        ArchiveEntry[] provisional = traversal.Entries.Where(static entry => entry.HasProvisionalName).ToArray();
        if (provisional.Length > 0) {
            yield return BuildWarningChunk(context.Source, archivePath, string.Empty, context.Warnings.Next(),
                $"{provisional.Length.ToString(CultureInfo.InvariantCulture)} ZIP {(provisional.Length == 1 ? "name is" : "names are")} not UTF-8 and "
                + $"without a declared encoding, such as {provisional[0].Path}. They are shown in code page 437. "
                + "Set ZipLegacyCodePage to the code page they were written in.", context.ReaderOptions.ComputeHashes);
        }

        var duplicatePathSet = new HashSet<string>(traversal.Entries.GroupBy(item => item.Path, StringComparer.Ordinal)
            .Where(group => group.Count() > 1).Select(group => group.Key), StringComparer.Ordinal);
        foreach (var entry in traversal.Entries) {
            context.Token.ThrowIfCancellationRequested();
            if (entry.IsDirectory) continue;
            var lastWriteTime = entry.LastWriteTime?.ToUniversalTime() ?? DateTimeOffset.MinValue;
            string entryArchivePath = duplicatePathSet.Contains(entry.Path)
                ? DuplicatePath(archivePath, entry.Ordinal) : archivePath;
            foreach (var chunk in EmitMember(entry.Path, entryArchivePath, entry.Length, lastWriteTime,
                         () => ReadAllBytes(archive, entry, context.Token), nestedDepth, archive.OperationBudget, context)) {
                yield return chunk;
            }
        }
    }

    /// <summary>A second container boundary keeps duplicate identities distinct without changing extensions.</summary>
    private static string DuplicatePath(string archivePath, int index) =>
        archivePath + "!/entry-" + index.ToString("D6", CultureInfo.InvariantCulture);

    /// <summary>Emits one archive member: a nested archive is read recursively, a supported document is parsed, and
    /// anything that cannot be read becomes a warning chunk. <paramref name="read"/> reserves Reader capacity before it
    /// allocates the payload.</summary>
    private static IEnumerable<ReaderChunk> EmitMember(string entryName, string archivePath, long length, DateTimeOffset? lastWriteTime,
        Func<byte[]> read, int nestedDepth, ArchiveOperationBudget budget, ReadContext context) {
        if (IsNamedNestedArchive(entryName, context.Archive)) {
            foreach (var chunk in ReadNested(entryName, archivePath, length, lastWriteTime, read, nestedDepth, budget, context)) yield return chunk;
            yield break;
        }
        ReaderOptions readerOptions = context.ReaderOptions;
        string? skip = readerOptions.MaxInputBytes.HasValue && length > readerOptions.MaxInputBytes.Value
            ? $"Skipped archive entry because it exceeds MaxInputBytes ({length} > {readerOptions.MaxInputBytes.Value})."
            : length > int.MaxValue ? "Skipped archive entry because it is too large to materialize in memory." : null;
        byte[]? bytes = null;
        if (skip == null) {
            try {
                bytes = read();
            } catch (Exception ex) when (IsRecoverable(ex)) {
                skip = $"Skipped archive entry due read error: {ex.GetType().Name}.";
            }
        }
        if (skip != null) {
            yield return BuildWarningChunk(context.Source, archivePath, entryName, context.Warnings.Next(), skip, readerOptions.ComputeHashes,
                sourceLengthBytes: length, sourceLastWriteTime: lastWriteTime);
            yield break;
        }

        string virtualPath = BuildVirtualPath(archivePath, entryName);
        OfficeDocumentReadResult? document = null;
        string? parseError = null;
        bool archive = false;
        try {
            using var content = new MemoryStream(bytes!, 0, (int)length, writable: false, publiclyVisible: true);
            archive = DocumentReaderEngine.ResolvesToHandler(content, entryName, readerOptions,
                OfficeDocumentReaderBuilderArchiveExtensions.HandlerId, context.Token);
            // Under a name that says nothing, a program or picture must not come back as text.
            if (!archive && readerOptions.DetectionMode != ReaderDetectionMode.PreferContent && !ShouldAttemptRead(entryName)
                && !ReaderNestedContent.CanReadContent(content, entryName, readerOptions, context.Token, out _)) throw new NotSupportedException();
            if (!archive) document = ReadMemberDocument(content, entryName, virtualPath, budget, context);
        } catch (NotSupportedException) when (!ShouldAttemptRead(entryName)) {
            context.ReportSkippedMember(archivePath, entryName,
                "Skipped archive entry because its content is unsupported by the configured Reader.");
        } catch (Exception ex) when (IsRecoverable(ex)) {
            parseError = "Skipped archive entry due parse error: " + Describe(ex);
        }
        if (parseError != null) {
            yield return BuildWarningChunk(context.Source, archivePath, entryName, context.Warnings.Next(), parseError, readerOptions.ComputeHashes,
                sourceLengthBytes: length, sourceLastWriteTime: lastWriteTime);
            yield break;
        }

        if (archive) {
            // An archive recognized by its content is still a nested archive, with the same limits and budget.
            foreach (var chunk in ReadNested(entryName, archivePath, length, lastWriteTime, () => bytes!, nestedDepth, budget, context)) yield return chunk;
            yield break;
        }

        if (document == null) yield break;

        string entrySourceId = ReaderSource.IdForMember(virtualPath);
        DocumentReaderEngine.ApplyExternalSourceMetadata(document, entrySourceId,
            lastWriteTime.HasValue ? NormalizeLastWriteUtc(lastWriteTime.Value) : null, length, readerOptions.ComputeHashes,
            descendantContainerPath: entryName);
        foreach (var child in document.Chunks) {
            context.Token.ThrowIfCancellationRequested();
            var chunk = child.CopyForContainer(virtualPath, entryName);
            ApplyVirtualSourceMetadata(chunk, context.Source, entrySourceId, readerOptions.ComputeHashes);
            yield return chunk;
        }
    }

    private static IEnumerable<ReaderChunk> ReadNested(string entryName, string archivePath, long length, DateTimeOffset? lastWriteTime,
        Func<byte[]> read, int nestedDepth, ArchiveOperationBudget budget, ReadContext context) {
        ReaderArchiveOptions options = context.Archive;
        ReaderOptions readerOptions = context.ReaderOptions;
        string? skip = !options.ReadNestedArchives ? "Skipped nested archive because ReadNestedArchives is disabled."
            : nestedDepth >= options.MaxNestedDepth ? $"Skipped nested archive because MaxNestedDepth ({options.MaxNestedDepth}) was reached."
            : options.MaxNestedArchiveBytes.HasValue && length > options.MaxNestedArchiveBytes.Value
                ? $"Skipped nested archive because size {length} exceeds MaxNestedArchiveBytes ({options.MaxNestedArchiveBytes.Value})."
            : readerOptions.MaxInputBytes.HasValue && length > readerOptions.MaxInputBytes.Value
                ? $"Skipped nested archive because it exceeds MaxInputBytes ({length} > {readerOptions.MaxInputBytes.Value})."
            : length > int.MaxValue ? "Skipped nested archive because it is too large to materialize in memory." : null;
        if (skip != null) {
            yield return BuildWarningChunk(context.Source, archivePath, entryName, context.Warnings.Next(), skip, readerOptions.ComputeHashes,
                sourceLengthBytes: length, sourceLastWriteTime: lastWriteTime);
            yield break;
        }

        using var nestedScope = ReaderReadScope.EnterContainer(readerOptions);
        List<ReaderChunk>? nestedChunks = null;
        string? error = null;
        byte[]? bytes = null;
        try {
            bytes = read();
        } catch (Exception ex) when (IsRecoverable(ex)) {
            error = $"Skipped nested archive due read error: {ex.GetType().Name}.";
        }
        if (error == null) {
            try {
                using var nestedStream = new MemoryStream(bytes!, 0, (int)length, writable: false);
                nestedChunks = ReadContainer(nestedStream, BuildVirtualPath(archivePath, entryName), nestedDepth + 1, budget.CreateNested(), context).ToList();
            } catch (Exception ex) when (IsRecoverable(ex)) {
                error = "Skipped nested archive due archive parse error: " + Describe(ex);
            }
        }
        if (error != null) {
            yield return BuildWarningChunk(context.Source, archivePath, entryName, context.Warnings.Next(), error, readerOptions.ComputeHashes,
                sourceLengthBytes: length, sourceLastWriteTime: lastWriteTime);
            yield break;
        }
        foreach (var chunk in nestedChunks!) yield return chunk;
    }

    /// <summary>Reports an exceeded archive limit. An archive inside another archive or document over one of its own limits is
    /// skipped with a warning, so the content around it is still read; an exhausted cumulative budget ends the whole read.</summary>
    private static Exception LimitExceeded(OfficeLimitExceededException error, int nestedDepth) =>
        (nestedDepth > 0 || ReaderReadScope.Current is { Depth: > 0 }) && !error.LimitName.StartsWith("Operation.", StringComparison.Ordinal)
            ? new InvalidDataException(error.Message, error)
            : ReaderLimit.Exceeded(error.LimitName, error.Limit, error);

    // A limit names the setting to raise, so the caller needs its message.
    private static string Describe(Exception error) =>
        (error as OfficeLimitExceededException ?? error.InnerException as OfficeLimitExceededException) is { } limit
            ? ReaderLimit.Describe(limit) : error.GetType().Name + ".";

    private static bool IsRecoverable(Exception error) => !ReaderLimit.IsTerminal(error)
        && error is not (OperationCanceledException or OfficeLimitExceededException { Owner: OfficeLimitOwners.Archives });

    private static ReaderArchiveOptions Normalize(ReaderArchiveOptions? options) {
        var source = options ?? new ReaderArchiveOptions();
        return new ReaderArchiveOptions {
            ReadNestedArchives = source.ReadNestedArchives,
            MaxNestedDepth = Math.Max(0, source.MaxNestedDepth),
            MaxNestedArchiveBytes = source.MaxNestedArchiveBytes.HasValue ? Math.Max(1, source.MaxNestedArchiveBytes.Value) : null,
            ReadInstallerPackages = source.ReadInstallerPackages,
            OperationBudget = source.OperationBudget,
            Password = source.Password,
            ZipLegacyCodePage = source.ZipLegacyCodePage,
            TarLegacyCodePage = source.TarLegacyCodePage,
            MaxInputBytes = Math.Max(1, source.MaxInputBytes),
            MaxEntryCount = Math.Max(1, source.MaxEntryCount)
        };
    }

    private static bool ShouldAttemptRead(string entryName) {
        if (ReaderNestedContent.CanRead(entryName)) return true;
        var kind = DocumentReaderEngine.DetectKind(entryName);
        if (kind != ReaderInputKind.Unknown) return true;

        var ext = Path.GetExtension(entryName);
        if (string.IsNullOrWhiteSpace(ext)) return false;
        return TextLikeExtensions.Contains(ext);
    }

    private static bool IsNamedNestedArchive(string entryName, ReaderArchiveOptions options) {
        string extension = DocumentReaderEngine.GetRoutingExtension(entryName);
        // Cabinet entries may be OneNote notebooks. Let the active Reader identify those from their content.
        return !DocumentReaderEngine.MayBeCabinetNotebook(extension)
            && (ArchiveExtensions.Contains(extension)
                || options.ReadInstallerPackages && string.Equals(extension, ".msi", StringComparison.OrdinalIgnoreCase));
    }

    private static byte[] ReadAllBytes(ArchiveReader archive, ArchiveEntry entry, CancellationToken cancellationToken,
        int nestedDepth = 0) {
        ReaderNestedContent.ReserveDecodedInput(entry.Length);
        try {
            using var source = archive.OpenRead(entry.Ordinal, cancellationToken);
            using var output = new MemoryStream(checked((int)entry.Length));
            source.CopyTo(output);
            byte[] payload = output.GetBuffer();
            ReaderNestedContent.MarkReservedPayload(payload);
            return payload;
        } catch (OfficeLimitExceededException error) {
            throw LimitExceeded(error, nestedDepth);
        }
    }

    private static ArchiveReader OpenInspection(Stream source, ArchiveReaderOptions options, int nestedDepth, CancellationToken token) {
        // Every caller holds either Reader's private snapshot or a verified nested member's immutable
        // bytes until inspection is disposed. Borrow that source instead of making a second snapshot.
        try { return ArchiveReader.OpenZipSnapshot(source, options, token, leaveOpen: true); }
        catch (OfficeLimitExceededException error) {
            throw LimitExceeded(error, nestedDepth);
        }
    }

    private static ArchiveReaderOptions InspectionOptions(ReaderArchiveOptions options, ArchiveOperationBudget budget) => new() {
        OperationBudget = budget, ZipLegacyCodePage = options.ZipLegacyCodePage, ReadProvisionalZipNames = true, TarLegacyCodePage = options.TarLegacyCodePage, Password = options.Password,
        MaxInputBytes = options.MaxInputBytes, MaxEntryCount = options.MaxEntryCount,
        // Inventory preserves oversized entries so ingestion policy can skip them with a warning.
        MaxEntryBytes = long.MaxValue, MaxExpandedBytes = long.MaxValue,
        // Decompression work is bounded by the read's operation budget, the one setting callers can raise.
        MaxDecompressionWorkBytes = long.MaxValue
    };

    private const long MaxUnknownMemberBytes = 32L * 1024 * 1024;

    /// <summary>State shared by every container and member of one read.</summary>
    private sealed class ReadContext {
        private readonly bool _captureDiagnostics = ReaderReadScope.CapturesDiagnostics;
        private List<OfficeDocumentDiagnostic>? _skippedMembers;
        private bool _skippedMemberDiagnosticsTruncated;
        private readonly HashSet<string> _unknownMembers = new(StringComparer.Ordinal);
        private readonly Dictionary<string, bool> _filteredMembers = new(StringComparer.Ordinal);
        private long _unknownMemberBytes = MaxUnknownMemberBytes;
        private int _uncapturedSkips;
        private string? _firstUncapturedSkip;

        internal ReadContext(ReaderSource source, ReaderOptions readerOptions, ArchiveTraversalOptions traversal,
            ReaderArchiveOptions archive, CancellationToken token) {
            Source = source;
            ReaderOptions = readerOptions;
            Traversal = traversal;
            Archive = archive;
            Token = token;
        }

        internal ReaderSource Source { get; }
        internal ReaderOptions ReaderOptions { get; }
        internal ArchiveTraversalOptions Traversal { get; }
        internal ReaderArchiveOptions Archive { get; }
        internal WarningCounter Warnings { get; } = new WarningCounter();
        internal CancellationToken Token { get; }
        internal string? TopLevelName { get; set; }

        /// <summary>Selects members without a known extension, such as README, for recognition by content. The smallest come first
        /// within a fixed total. Looking into a member must not cost a document, so none is selected when the caller set a limit
        /// that the documents could reach, and otherwise only what they leave of the selection is used.</summary>
        internal void SelectUnknownMembers(string archivePath, IEnumerable<ArchiveEntry> entries, Func<ArchiveEntry, string> name,
            ArchiveOperationBudget budget) {
            if (ReaderReadScope.Current?.Budget?.LimitsContent == true) return;
            long bytes = Traversal.MaxExpandedBytes ?? long.MaxValue, named = 0;
            long count = Math.Max(1, Traversal.MaxSelectedEntryCount);
            // Entries with the same name are selected together.
            var unknown = new Dictionary<string, (long Bytes, int Count)>(StringComparer.Ordinal);
            foreach (ArchiveEntry entry in entries) {
                if (!entry.CanRead) continue;
                string path = name(entry);
                if (IsNamedNestedArchive(path, Archive) || ShouldAttemptRead(path)) {
                    // A document that the filter leaves out takes nothing from the limits.
                    if (!AskFilter(archivePath, path)) continue;
                    named += Math.Min(Math.Max(0, entry.Length), long.MaxValue / 2 - named);
                    count--;
                } else if (entry.Length <= Math.Min(_unknownMemberBytes, Traversal.MaxEntryBytes ?? long.MaxValue)) {
                    (long size, int members) = unknown.TryGetValue(path, out (long, int) known) ? known : default;
                    unknown[path] = (size + Math.Max(0, entry.Length), members + 1);
                }
            }
            if (unknown.Count == 0 || !budget.HasAmpleReadCapacity(named)) return;
            bytes = Math.Min(bytes - named, _unknownMemberBytes);
            foreach (KeyValuePair<string, (long Bytes, int Count)> member in unknown.OrderBy(static member => member.Value.Bytes)) {
                if (count <= 0 || member.Value.Bytes > bytes) break;
                if (member.Value.Count > count || ArchiveReader.IsUnsafePath(member.Key)
                    || member.Key.Count(static character => character == '/') >= Math.Max(1, Traversal.MaxPathDepth)) continue;
                if (!AskFilter(archivePath, member.Key)) continue;
                _unknownMembers.Add(BuildVirtualPath(archivePath, member.Key));
                bytes -= member.Value.Bytes;
                _unknownMemberBytes -= member.Value.Bytes;
                count -= member.Value.Count;
            }
        }

        // Asks the caller's filter ahead of the read, which then uses the same answer.
        private bool AskFilter(string archivePath, string name) {
            if (Traversal.IncludeFile is not { } include) return true;
            string path = BuildVirtualPath(archivePath, name);
            if (!_filteredMembers.TryGetValue(path, out bool included)) _filteredMembers[path] = included = include(name);
            return included;
        }

        /// <summary>Applies the caller's filter, which has already seen some of the members.</summary>
        internal bool Includes(string archivePath, string name) => Traversal.IncludeFile is not { } include
            || (_filteredMembers.TryGetValue(BuildVirtualPath(archivePath, name), out bool included) ? included : include(name));

        internal bool IsSelectedUnknownMember(string archivePath, string name) => _unknownMembers.Contains(BuildVirtualPath(archivePath, name));

        internal void ReportSkippedMember(string archivePath, string name, string warning) {
            if (!_captureDiagnostics) {
                _firstUncapturedSkip ??= BuildVirtualPath(archivePath, name);
                _uncapturedSkips++;
                return;
            }
            if (_skippedMemberDiagnosticsTruncated) return;

            var diagnostics = _skippedMembers ??= new List<OfficeDocumentDiagnostic>();
            int limit = Math.Max(1, Traversal.MaxDiagnostics);
            if (diagnostics.Count < limit) {
                diagnostics.Add(SkippedMemberDiagnostic(BuildVirtualPath(archivePath, name), warning));
                return;
            }

            diagnostics[limit - 1] = SkippedMemberDiagnostic(Source.Path,
                $"Further archive member diagnostics were omitted after MaxDiagnostics ({limit}) was reached.");
            _skippedMemberDiagnosticsTruncated = true;
        }

        /// <summary>Records the skipped members. A read that only returns chunks gets one chunk that counts them.</summary>
        internal ReaderChunk? PublishSkippedMembers() {
            if (_skippedMembers != null) ReaderReadScope.RecordDiagnostics(_skippedMembers);
            if (_uncapturedSkips == 0) return null;
            string warning = $"Skipped {_uncapturedSkips.ToString(CultureInfo.InvariantCulture)} archive {(_uncapturedSkips == 1 ? "entry" : "entries")} "
                + $"in a format the configured Reader does not read, such as {_firstUncapturedSkip}.";
            // The notice must not end a read whose content fits the limits.
            if (ReaderReadScope.Current?.Budget?.HasRoomForChunk(warning.Length) == false) return null;
            return BuildWarningChunk(Source, Source.Path, string.Empty, Warnings.Next(), warning, ReaderOptions.ComputeHashes);
        }

        private static OfficeDocumentDiagnostic SkippedMemberDiagnostic(string path, string warning) =>
            DocumentReaderEngine.BuildWarningDiagnostic(warning, new ReaderLocation {
                Path = path,
                SourceBlockKind = DocumentReaderEngine.ArchiveOmissionKind
            });
    }
}
