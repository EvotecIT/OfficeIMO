using System.Globalization;

namespace OfficeIMO.Reader;

internal static partial class DocumentReaderEngine {
    private const long DefaultUnidentifiedStreamMaxInputBytes = 64L * 1024L * 1024L;

    internal static string NormalizeExtension(string? extension) {
        string value = extension ?? string.Empty;
        if (string.IsNullOrWhiteSpace(value)) return string.Empty;
        string normalized = value.Trim();
        if (!normalized.StartsWith(".", StringComparison.Ordinal)) normalized = "." + normalized;
        return normalized.ToLowerInvariant();
    }

    private static string? TryGetExtension(string? path) {
        if (string.IsNullOrWhiteSpace(path)) return null;
        string logicalExtension = ReaderLogicalPath.GetExtension(path!);
        if (logicalExtension.Length > 1) return logicalExtension;
        try {
            return Path.GetExtension(path);
        } catch (ArgumentException) {
            return null;
        } catch (NotSupportedException) {
            return null;
        }
    }

    /// <summary>
    /// Returns the normalized extension used to select a handler. An extensionless source file named by convention,
    /// such as <c>Dockerfile</c> or <c>Gemfile</c>, routes as the extension that owns its language.
    /// </summary>
    internal static string GetRoutingExtension(string? path) {
        if (!string.IsNullOrWhiteSpace(path)) {
            foreach (string compound in GetActiveHandlerRegistry().CompoundExtensions)
                if (path!.EndsWith(compound, StringComparison.OrdinalIgnoreCase)) return compound;
        }
        string extension = NormalizeExtension(TryGetExtension(path));
        if (extension.Length > 0 || string.IsNullOrWhiteSpace(path)) return extension;
        return ReaderSourceCodeLanguages.TryGetExtensionFromFileName(ReaderLogicalPath.GetFileName(path!), out string mapped)
            ? mapped
            : extension;
    }

    private static bool TryResolveCustomHandlerByPath(string path, out ReaderHandlerDescriptor handler) =>
        TryResolveCustomHandlerByExtension(GetRoutingExtension(path), out handler);

    private static bool TryResolveCustomHandlerBySourceName(string? sourceName, out ReaderHandlerDescriptor handler) =>
        TryResolveCustomHandlerByExtension(GetRoutingExtension(sourceName), out handler);

    internal static bool CanReadNestedSource(string sourceName) =>
        TryResolveCustomHandlerBySourceName(sourceName, out ReaderHandlerDescriptor handler) &&
        handler.SupportsStreamInput;

    private static bool TryResolveCustomHandlerByExtension(string extension, out ReaderHandlerDescriptor handler) =>
        GetActiveHandlerRegistry().TryResolve(extension, out handler);

    private static bool TryResolveCustomHandlerByKind(ReaderInputKind kind, bool pathInput, out ReaderHandlerDescriptor handler) =>
        GetActiveHandlerRegistry().TryResolveByKind(kind, pathInput, out handler);

    internal static long? ResolveInitialMaxInputBytes(string? sourceName, ReaderOptions options) {
        ArgumentNullException.ThrowIfNull(options);
        if (options.DetectionMode == ReaderDetectionMode.PreferContent)
            return CombineMaxInputBytes(ResolvePreferContentInputLimit(sourceName, options, requireStreamInput: false), options.InputByteBudget);
        if (!TryResolveCustomHandlerBySourceName(sourceName, out ReaderHandlerDescriptor handler) ||
            !handler.SupportsPathInput) return CombineMaxInputBytes(options.MaxInputBytes, options.InputByteBudget);
        long? configured = options.MaxInputBytes ?? handler.ResolveDefaultMaxInputBytes(sourceName);
        return CombineMaxInputBytes(CombineMaxInputBytes(configured, handler.ResolveInputCeiling(options)), options.InputByteBudget);
    }

    internal static long? ResolveStreamMaxInputBytes(string? sourceName, ReaderOptions options, bool streamCanSeek) {
        if (options.DetectionMode == ReaderDetectionMode.PreferContent)
            return ResolvePreferContentInputLimit(sourceName, options, requireStreamInput: true);
        long? configured;
        if (options.MaxInputBytes.HasValue) configured = options.MaxInputBytes;
        else if (TryResolveCustomHandlerBySourceName(sourceName, out ReaderHandlerDescriptor handler) &&
            handler.SupportsStreamInput) configured = handler.ResolveDefaultMaxInputBytes(sourceName);
        else configured = streamCanSeek ? null : DefaultUnidentifiedStreamMaxInputBytes;
        return CombineHandlerInputCeiling(sourceName, configured, options, requireStreamInput: true);
    }

    private static long ResolvePreferContentInputLimit(string? sourceName, ReaderOptions options,
        bool requireStreamInput) {
        if (options.MaxInputBytes.HasValue) return CombineHandlerInputCeiling(
            sourceName, options.MaxInputBytes.Value, options, requireStreamInput)
            ?? options.MaxInputBytes.Value;
        if (!TryResolveCustomHandlerBySourceName(sourceName, out ReaderHandlerDescriptor handler)
            || (requireStreamInput ? !handler.SupportsStreamInput : !handler.SupportsPathInput)) {
            return DefaultUnidentifiedStreamMaxInputBytes;
        }
        long? knownLimit = CombineMaxInputBytes(handler.ResolveDefaultMaxInputBytes(sourceName),
            handler.ResolveInputCeiling(options));
        return knownLimit ?? DefaultUnidentifiedStreamMaxInputBytes;
    }

    private static long? CombineHandlerInputCeiling(string? sourceName, long? configured, ReaderOptions options, bool requireStreamInput) {
        if (TryResolveCustomHandlerBySourceName(sourceName, out ReaderHandlerDescriptor handler) &&
            (requireStreamInput ? handler.SupportsStreamInput : handler.SupportsPathInput)) {
            return CombineMaxInputBytes(configured, handler.ResolveInputCeiling(options));
        }
        return configured;
    }

    internal static ReaderInputLimitProbe? ResolveStreamInputLimitProbe(string? sourceName, ReaderOptions options) {
        if (options.DetectionInspectContainers && string.IsNullOrEmpty(TryGetExtension(sourceName)) &&
            TryResolveCustomHandlerByKind(ReaderInputKind.Project, false, out var project) &&
            (project.ResolveInputCeiling(options) ?? (options.MaxInputBytes.HasValue ? null : project.DefaultMaxInputBytes)) is long ceiling) {
            // A nameless stream has no extension policy. Apply the registered limit as soon as
            // the bounded prefix contains enough of the compound directory to identify Project.
            int length = Math.Max(1, Math.Min(options.DetectionMaxProbeBytes, ReaderOptions.MaxDetectionProbeBytes));
            return new ReaderInputLimitProbe(length, prefix => {
                if (prefix.Length < 8 || prefix.Span[0] != 0xd0) return null;
                var bytes = prefix.ToArray();
                if (!IsOleCompound(bytes)) return null;
                using var input = new MemoryStream(bytes, writable: false);
                return InspectOfficeCompound(input, 0, options.DetectionMaxContainerEntries).Kind == ReaderInputKind.Project
                    ? ceiling : null;
            });
        }
        if (options.DetectionMode == ReaderDetectionMode.PreferContent) return null;
        if (!TryResolveCustomHandlerBySourceName(sourceName, out ReaderHandlerDescriptor handler) ||
            !handler.SupportsStreamInput) return null;
        return ResolveSelectedHandlerInputLimitProbe(handler);
    }

    internal static ReaderInputLimitProbe? ResolveSelectedHandlerInputLimitProbe(ReaderHandlerDescriptor handler) =>
        handler.ResolveMaxInputBytesFromPrefix == null
            ? null
            : new ReaderInputLimitProbe(handler.InputLimitProbeBytes, handler.ResolveMaxInputBytesFromPrefix);

    internal static long? ResolveSelectedHandlerMaxInputBytes(
        ReaderHandlerDescriptor handler,
        string? sourceName,
        ReaderOptions options) {
        long? configured = options.MaxInputBytes ?? handler.ResolveDefaultMaxInputBytes(sourceName);
        return CombineMaxInputBytes(CombineMaxInputBytes(configured, handler.ResolveInputCeiling(options)), options.InputByteBudget);
    }

    private static long? CombineMaxInputBytes(long? configured, long? ceiling) =>
        configured.HasValue && ceiling.HasValue
            ? Math.Min(configured.Value, ceiling.Value)
            : configured ?? ceiling;

    internal static ReaderOptions ApplyFolderInputBudget(ReaderOptions? options, long maximumBytes) {
        ReaderOptions effective = NormalizeOptions(options);
        effective.InputByteBudget = CombineMaxInputBytes(effective.InputByteBudget, maximumBytes);
        return effective;
    }

    internal static long? ResolveHandlerDefaultMaxInputBytes(string? sourceName) {
        return TryResolveCustomHandlerBySourceName(sourceName, out ReaderHandlerDescriptor handler)
            ? handler.ResolveDefaultMaxInputBytes(sourceName)
            : null;
    }

    internal static ReaderOptions NormalizeOptions(ReaderOptions? options, bool inheritProjection = true) {
        ReaderOptions? source = options;
        if (source != null && source.Projection != ReaderProjection.Full && source.Projection != ReaderProjection.TextAndMetadata
            && source.Projection != ReaderProjection.Text)
            throw new ArgumentOutOfRangeException(nameof(ReaderOptions.Projection));
        if (source?.OpenXmlMaxPartUncompressedBytes < 1)
            throw new ArgumentOutOfRangeException(nameof(ReaderOptions.OpenXmlMaxPartUncompressedBytes));
        if (source?.OpenXmlMaxTotalUncompressedBytes < 1)
            throw new ArgumentOutOfRangeException(nameof(ReaderOptions.OpenXmlMaxTotalUncompressedBytes));
        if (source != null && source.LayoutTimeout != Timeout.InfiniteTimeSpan &&
            (source.LayoutTimeout <= TimeSpan.Zero || source.LayoutTimeout.TotalMilliseconds > int.MaxValue))
            throw new ArgumentOutOfRangeException(nameof(ReaderOptions.LayoutTimeout),
                "LayoutTimeout must be positive and at most Int32.MaxValue milliseconds, or Timeout.InfiniteTimeSpan.");
        ReaderProjection projection = RequestedProjection(source);
        if (inheritProjection && ReaderReadScope.Current is { } scope) projection = NarrowestProjection(scope.Projection, projection);
        var clone = new ReaderOptions {
            // Handlers see the text-and-metadata profile for a text read; the read scope reduces the result to text.
            Projection = projection == ReaderProjection.Text ? ReaderProjection.TextAndMetadata : projection,
            TextOnly = projection == ReaderProjection.Text,
            FolderOptions = source?.FolderOptions == null ? null : NormalizeFolderOptions(source.FolderOptions),
            MaxInputBytes = source?.MaxInputBytes,
            InputByteBudget = source?.InputByteBudget,
            StrictFormatLimits = source?.StrictFormatLimits ?? false,
            ResourceLimits = source?.ResourceLimits?.CloneValidated(),
            Inspection = source?.Inspection?.CloneValidated(),
            TextEncoding = source?.TextEncoding == null ? null : (Encoding)source.TextEncoding.Clone(),
            ThrowOnInvalidTextBytes = source?.ThrowOnInvalidTextBytes ?? false,
            OpenXmlMaxCharactersInPart = source == null ? ReaderOptions.DefaultOpenXmlMaxCharactersInPart : source.OpenXmlMaxCharactersInPart,
            OpenXmlMaxPartUncompressedBytes = source?.OpenXmlMaxPartUncompressedBytes,
            OpenXmlMaxTotalUncompressedBytes = source?.OpenXmlMaxTotalUncompressedBytes,
            MaxOpenXmlImageAssets = source == null ? ReaderOptions.DefaultMaxOpenXmlImageAssets : source.MaxOpenXmlImageAssets,
            OpenPassword = source?.OpenPassword,
            LayoutTimeout = source?.LayoutTimeout ?? Timeout.InfiniteTimeSpan,
            MaxOpenXmlImagePlacementsPerRelationship = source == null ? ReaderOptions.DefaultMaxOpenXmlImagePlacementsPerRelationship : source.MaxOpenXmlImagePlacementsPerRelationship,
            MaxOpenXmlImageAssetBytes = source == null ? ReaderOptions.DefaultMaxOpenXmlImageAssetBytes : source.MaxOpenXmlImageAssetBytes,
            MaxOpenXmlImageTotalAssetBytes = source == null ? ReaderOptions.DefaultMaxOpenXmlImageTotalAssetBytes : source.MaxOpenXmlImageTotalAssetBytes,
            MaxChars = source?.MaxChars ?? 8_000,
            MaxTableRows = source?.MaxTableRows ?? ReaderOptions.DefaultMaxTableRows,
            ComputeHashes = source?.ComputeHashes ?? true,
            DetectionMode = source?.DetectionMode ?? ReaderDetectionMode.ContentWhenUnknown,
            DetectionMaxProbeBytes = source?.DetectionMaxProbeBytes ?? ReaderOptions.DefaultDetectionMaxProbeBytes,
            DetectionMaxContainerEntries = source?.DetectionMaxContainerEntries ?? ReaderOptions.DefaultDetectionMaxContainerEntries,
            DetectionInspectContainers = source?.DetectionInspectContainers ?? true,
            OpenFile = source?.OpenFile,
            LocalPath = source?.LocalPath
        };

        clone.MaxChars = Math.Max(256, clone.MaxChars);
        clone.MaxTableRows = Math.Max(1, clone.MaxTableRows);
        clone.DetectionMaxProbeBytes = Math.Max(1, Math.Min(ReaderOptions.MaxDetectionProbeBytes, clone.DetectionMaxProbeBytes));
        clone.DetectionMaxContainerEntries = Math.Max(1, Math.Min(ReaderOptions.MaxDetectionContainerEntries, clone.DetectionMaxContainerEntries));
        return clone;
    }

    private static ReaderFolderOptions NormalizeFolderOptions(ReaderFolderOptions? options) {
        var clone = new ReaderFolderOptions {
            Recurse = options?.Recurse ?? true,
            MaxFiles = Math.Max(1, options?.MaxFiles ?? int.MaxValue),
            MaxTraversalEntries = Math.Max(1, options?.MaxTraversalEntries ?? int.MaxValue),
            MaxTotalBytes = options?.MaxTotalBytes,
            Extensions = options?.Extensions == null ? null : options.Extensions.ToArray(),
            SkipReparsePoints = options?.SkipReparsePoints ?? true,
            DeterministicOrder = options?.DeterministicOrder ?? true
        };
        if (clone.MaxTotalBytes.HasValue && clone.MaxTotalBytes.Value < 1) clone.MaxTotalBytes = 1;
        // Followed links can lead back into the same folder, so that search never runs without an end.
        if (!clone.SkipReparsePoints) clone.MaxTraversalEntries = Math.Min(clone.MaxTraversalEntries, ReaderFolderOptions.MaxLinkedTraversalEntries);
        return clone;
    }

    private static HashSet<string> NormalizeExtensions(IReadOnlyList<string>? configuredExtensions) {
        IEnumerable<string> source = configuredExtensions == null || configuredExtensions.Count == 0
            ? GetActiveHandlerRegistry().Extensions
            : configuredExtensions;
        return new HashSet<string>(
            source.Select(NormalizeExtension).Where(static extension => extension.Length > 0),
            StringComparer.OrdinalIgnoreCase);
    }

    private static void EnforceFileSize(string path, long? maxBytes) => ReaderInputLimits.EnforceFileSize(path, maxBytes);

    private static MemoryStream CopyToMemory(Stream stream, CancellationToken cancellationToken, long? maxInputBytes = null) {
        ArgumentNullException.ThrowIfNull(stream);
        var result = new MemoryStream();
        var buffer = new byte[64 * 1024];
        long total = 0;
        try {
            while (true) {
                cancellationToken.ThrowIfCancellationRequested();
                int read = stream.Read(buffer, 0, buffer.Length);
                if (read == 0) break;
                total += read;
                if (maxInputBytes.HasValue && total > maxInputBytes.Value) {
                    throw ReaderLimit.Document(nameof(ReaderOptions.MaxInputBytes), maxInputBytes, $"Input exceeds MaxInputBytes ({total.ToString(CultureInfo.InvariantCulture)} > {maxInputBytes.Value.ToString(CultureInfo.InvariantCulture)}).");
                }
                result.Write(buffer, 0, read);
            }
            result.Position = 0;
            return result;
        } catch {
            result.Dispose();
            throw;
        }
    }
}

internal sealed class ReaderInputLimitProbe {
    internal ReaderInputLimitProbe(int prefixLength, Func<ReadOnlyMemory<byte>, long?> resolveMaxInputBytes) {
        PrefixLength = prefixLength;
        ResolveMaxInputBytes = resolveMaxInputBytes;
    }

    internal int PrefixLength { get; }
    internal Func<ReadOnlyMemory<byte>, long?> ResolveMaxInputBytes { get; }
}
