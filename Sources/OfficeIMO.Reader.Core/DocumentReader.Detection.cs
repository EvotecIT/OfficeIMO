using System.Buffers.Binary;
using System.Text;

namespace OfficeIMO.Reader;

internal static partial class DocumentReaderEngine {
    /// <summary>
    /// Detects a file kind from extension and bounded content evidence.
    /// </summary>
    public static ReaderDetectionResult Detect(string path, ReaderDetectionOptions? options = null) {
        ArgumentNullException.ThrowIfNull(path);
        if (Directory.Exists(path)) return DetectDirectoryBundle(path);
        ValidateFilePath(path);
        ReaderDetectionOptions effectiveOptions = NormalizeDetectionOptions(options);
        ReaderDetectionResult extensionResult = BuildExtensionDetection(path);
        if (!ShouldInspectContent(extensionResult, effectiveOptions)) {
            return extensionResult;
        }

        using var stream = OpenPathForContentDetection(path);
        return DetectCore(stream, path, effectiveOptions, extensionResult);
    }

    /// <summary>
    /// Detects a stream kind from source-name and bounded content evidence. Seekable streams are restored
    /// to their original position. Non-seekable streams are advanced by at most <see cref="ReaderDetectionOptions.MaxProbeBytes"/>.
    /// </summary>
    public static ReaderDetectionResult Detect(
        Stream stream,
        string? sourceName = null,
        ReaderDetectionOptions? options = null) {
        ValidateReadableStream(stream);
        ReaderDetectionOptions effectiveOptions = NormalizeDetectionOptions(options);
        string logicalSourceName = NormalizeLogicalSourceName(sourceName, "memory");
        ReaderDetectionResult extensionResult = BuildExtensionDetection(logicalSourceName);
        if (!ShouldInspectContent(extensionResult, effectiveOptions)) {
            return extensionResult;
        }

        return DetectCore(stream, logicalSourceName, effectiveOptions, extensionResult);
    }

    /// <summary>
    /// Detects a byte payload kind from source-name and bounded content evidence.
    /// </summary>
    public static ReaderDetectionResult Detect(
        byte[] bytes,
        string? sourceName = null,
        ReaderDetectionOptions? options = null) {
        ArgumentNullException.ThrowIfNull(bytes);
        using var stream = new MemoryStream(bytes, writable: false);
        return Detect(stream, sourceName, options);
    }

    /// <summary>
    /// Asynchronously detects a file kind from extension and bounded content evidence.
    /// </summary>
    public static async Task<ReaderDetectionResult> DetectAsync(
        string path,
        ReaderDetectionOptions? options = null,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        ArgumentNullException.ThrowIfNull(path);
        if (Directory.Exists(path)) return DetectDirectoryBundle(path);
        ValidateFilePath(path);
        ReaderDetectionOptions effectiveOptions = NormalizeDetectionOptions(options);
        ReaderDetectionResult extensionResult = BuildExtensionDetection(path);
        if (!ShouldInspectContent(extensionResult, effectiveOptions)) {
            return extensionResult;
        }

        using var stream = OpenPathForContentDetection(path);
        return await DetectCoreAsync(stream, path, effectiveOptions, extensionResult, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>
    /// Asynchronously detects a stream kind from source-name and bounded content evidence.
    /// Seekable streams are restored to their original position.
    /// </summary>
    public static async Task<ReaderDetectionResult> DetectAsync(
        Stream stream,
        string? sourceName = null,
        ReaderDetectionOptions? options = null,
        CancellationToken cancellationToken = default) {
        ValidateReadableStream(stream);
        ReaderDetectionOptions effectiveOptions = NormalizeDetectionOptions(options);
        string logicalSourceName = NormalizeLogicalSourceName(sourceName, "memory");
        ReaderDetectionResult extensionResult = BuildExtensionDetection(logicalSourceName);
        if (!ShouldInspectContent(extensionResult, effectiveOptions)) {
            return extensionResult;
        }

        return await DetectCoreAsync(
            stream,
            logicalSourceName,
            effectiveOptions,
            extensionResult,
            cancellationToken).ConfigureAwait(false);
    }

    /// <summary>
    /// Asynchronously detects a byte payload kind from source-name and bounded content evidence.
    /// </summary>
    public static async Task<ReaderDetectionResult> DetectAsync(
        byte[] bytes,
        string? sourceName = null,
        ReaderDetectionOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(bytes);
        using var stream = new MemoryStream(bytes, writable: false);
        return await DetectAsync(stream, sourceName, options, cancellationToken).ConfigureAwait(false);
    }

    private static ReaderDetectionResult DetectForRead(string path,
        ReaderOptions options, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        ReaderDetectionResult detection = Detect(path,
            CreateReadDetectionOptions(path, options));
        cancellationToken.ThrowIfCancellationRequested();
        return ResolveEncryptedOpenXmlDetection(path, options, detection,
            cancellationToken);
    }

    private static ReaderDetectionResult DetectForRead(Stream stream,
        string? sourceName, ReaderOptions options,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        ReaderDetectionResult detection = Detect(stream, sourceName,
            CreateReadDetectionOptions(stream, sourceName, options));
        cancellationToken.ThrowIfCancellationRequested();
        return ResolveEncryptedOpenXmlDetection(stream, sourceName,
            options, detection, cancellationToken);
    }

    private static bool TryResolvePathHandler(
        string path,
        ReaderOptions options,
        CancellationToken cancellationToken,
        out ReaderHandlerDescriptor handler,
        out ReaderDetectionResult detection) {
        detection = DetectForRead(path, options, cancellationToken);
        return TrySelectPathHandler(path, options, detection, cancellationToken, out handler);
    }

    private static bool TrySelectPathHandler(
        string path,
        ReaderOptions options,
        ReaderDetectionResult detection,
        CancellationToken cancellationToken,
        out ReaderHandlerDescriptor handler) {
        bool hasExtensionHandler = TryResolveCustomHandlerByPath(path, out ReaderHandlerDescriptor extensionHandler) &&
                                   extensionHandler.SupportsPathInput &&
                                   !IsCabinetNotebook(detection);
        bool contentOverridesExtension = ContentOverridesExtension(options, detection, hasExtensionHandler, pathInput: true);
        if (contentOverridesExtension) {
            if (hasExtensionHandler && ValidateExtensionHandler(path, extensionHandler, options, cancellationToken)) {
                handler = extensionHandler;
                ReconcileValidatedExtension(detection, handler);
            } else if (!TryResolveDetectedHandler(detection, pathInput: true, out handler)) {
                return false;
            }
        } else if (hasExtensionHandler) {
            handler = extensionHandler;
        } else if (!TryResolveDetectedHandler(detection, pathInput: true, out handler)) {
            return false;
        }
        ValidateProjection(handler, options, path);
        ReaderInputLimits.EnforceFileSize(
            path,
            ResolveSelectedHandlerMaxInputBytes(handler, path, options),
            ResolveSelectedHandlerInputLimitProbe(handler),
            cancellationToken);
        return true;
    }

    private static bool TryResolveStreamHandler(
        Stream stream,
        string? sourceName,
        ReaderOptions options,
        CancellationToken cancellationToken,
        out ReaderHandlerDescriptor handler,
        out ReaderDetectionResult detection) {
        detection = DetectForRead(stream, sourceName, options,
            cancellationToken);
        return TrySelectStreamHandler(stream, sourceName, options, detection, cancellationToken, out handler);
    }

    private static bool TrySelectStreamHandler(
        Stream stream,
        string? sourceName,
        ReaderOptions options,
        ReaderDetectionResult detection,
        CancellationToken cancellationToken,
        out ReaderHandlerDescriptor handler) {
        bool hasExtensionHandler = TryResolveCustomHandlerBySourceName(sourceName, out ReaderHandlerDescriptor extensionHandler) &&
                                   extensionHandler.SupportsStreamInput &&
                                   !IsCabinetNotebook(detection);
        bool contentOverridesExtension = ContentOverridesExtension(options, detection, hasExtensionHandler, pathInput: false);
        if (contentOverridesExtension) {
            if (hasExtensionHandler && ValidateExtensionHandler(stream, sourceName, extensionHandler, options, cancellationToken)) {
                handler = extensionHandler;
                ReconcileValidatedExtension(detection, handler);
            } else if (!TryResolveDetectedHandler(detection, pathInput: false, out handler)) {
                return false;
            }
        } else if (hasExtensionHandler) {
            handler = extensionHandler;
        } else if (!TryResolveDetectedHandler(detection, pathInput: false, out handler)) {
            return false;
        }
        ValidateProjection(handler, options, sourceName);
        ReaderInputLimits.EnforceSeekableStreamSize(
            stream,
            ResolveSelectedHandlerMaxInputBytes(handler, sourceName, options),
            ResolveSelectedHandlerInputLimitProbe(handler),
            cancellationToken);
        return true;
    }

    /// <summary>Whether the active handler set would dispatch this nested source to the given handler.</summary>
    internal static bool ResolvesToHandler(Stream stream, string sourceName, ReaderOptions options, string handlerId,
        CancellationToken cancellationToken) {
        ReaderOptions effective = NormalizeOptions(options);
        // A registered extension decides on its own unless content is preferred or contradicts the text it promises.
        if (CreateReadDetectionOptions(stream, sourceName, effective).Mode != ReaderDetectionMode.PreferContent && CanReadNestedSource(sourceName)
            && !MayBeCabinetNotebook(TryGetExtension(sourceName))) return false;
        return TryResolveStreamHandler(stream, sourceName, effective, cancellationToken, out ReaderHandlerDescriptor handler, out _) &&
               string.Equals(handler.Id, handlerId, StringComparison.Ordinal);
    }

    /// <summary>Whether content alone selects a format handler. The explicit unknown-payload fallback does not count.</summary>
    internal static bool CanReadNestedContent(Stream stream, string sourceName, ReaderOptions options,
        CancellationToken cancellationToken, out ReaderInputKind kind) {
        ReaderDetectionResult detection = DetectForRead(stream, sourceName, NormalizeOptions(options), cancellationToken);
        kind = detection.Kind;
        return (detection.Kind != ReaderInputKind.Unknown || detection.ContentExtension != null) &&
               TryResolveDetectedHandler(detection, pathInput: false, out _) &&
               !(detection.Kind is ReaderInputKind.Text or ReaderInputKind.Markdown or ReaderInputKind.Csv && HasBinaryBytes(stream, cancellationToken));
    }

    /// <summary>Whether content that begins like text holds a zero byte anywhere, as binary files with a text header do.
    /// Text with a UTF-16 or UTF-32 mark may hold them. The stream position is restored.</summary>
    private static bool HasBinaryBytes(Stream stream, CancellationToken cancellationToken) {
        long position = stream.Position;
        try {
            byte[] buffer = new byte[64 * 1024];
            bool first = true;
            int read;
            while ((read = stream.Read(buffer, 0, buffer.Length)) > 0) {
                cancellationToken.ThrowIfCancellationRequested();
                if (first && read >= 2 && (buffer[0] == 0xFF && buffer[1] == 0xFE || buffer[0] == 0xFE && buffer[1] == 0xFF ||
                    read >= 4 && buffer[0] == 0 && buffer[1] == 0 && buffer[2] == 0xFE && buffer[3] == 0xFF)) return false;
                first = false;
                if (Array.IndexOf(buffer, (byte)0, 0, read) >= 0) return true;
            }
            return false;
        } finally {
            stream.Position = position;
        }
    }

    /// <summary>Whether the beginning of the content decodes as text. The stream position is restored.</summary>
    internal static bool IsNestedText(Stream stream) {
        long position = stream.Position;
        try {
            byte[] prefix = ReadDetectionPrefix(stream, ReaderOptions.DefaultDetectionMaxProbeBytes);
            return DecodeTextPrefix(prefix) != null;
        } finally {
            stream.Position = position;
        }
    }

    private static bool TryResolveDetectedHandler(
        ReaderDetectionResult detection,
        bool pathInput,
        out ReaderHandlerDescriptor handler) {
        if (TryResolveShebangHandler(detection, pathInput, out handler)) {
            return true;
        }
        if (detection.ContentExtension != null && detection.Kind == detection.ContentKind) {
            // A recognized format without its handler is unsupported; another handler would only return its bytes as text.
            return TryResolveCustomHandlerByExtension(detection.ContentExtension, out handler) &&
                   (pathInput ? handler.SupportsPathInput : handler.SupportsStreamInput);
        }
        if (TryResolveCustomHandlerByKind(detection.Kind, pathInput, out handler)) {
            return true;
        }

        if (!CanUseZipContainerFallback(detection)) {
            return false;
        }

        return TryResolveCustomHandlerByKind(ReaderInputKind.Zip, pathInput, out handler);
    }

    private const string ShebangEvidencePrefix = "text:shebang:";

    /// <summary>Routes an extensionless script to the handler that owns its interpreter's file extension.</summary>
    private static bool TryResolveShebangHandler(ReaderDetectionResult detection, bool pathInput,
        out ReaderHandlerDescriptor handler) {
        handler = null!;
        if (detection.Kind != ReaderInputKind.Text) return false;
        foreach (string evidence in detection.Evidence) {
            if (!evidence.StartsWith(ShebangEvidencePrefix, StringComparison.Ordinal)) continue;
            return TryResolveCustomHandlerByExtension(evidence.Substring(ShebangEvidencePrefix.Length), out handler) &&
                   (pathInput ? handler.SupportsPathInput : handler.SupportsStreamInput);
        }
        return false;
    }

    private static void ReconcileValidatedExtension(ReaderDetectionResult detection,
        ReaderHandlerDescriptor handler) {
        detection.ContentKind = handler.Kind;
        detection.ContentConfidence = ReaderDetectionConfidence.High;
        detection.Kind = handler.Kind;
        detection.Confidence = ReaderDetectionConfidence.High;
        detection.Evidence = detection.Evidence.Concat(new[] { "extension-validation-probe" }).ToArray();
    }

    private static bool CanUseZipContainerFallback(ReaderDetectionResult detection) {
        return detection.Kind == ReaderInputKind.OpenDocument && !detection.Evidence.Contains("text:flat-opendocument-root");
    }

    private static async Task<HandlerDetectionResolution> ResolvePathHandlerAsync(
        string path,
        ReaderOptions options,
        CancellationToken cancellationToken) {
        ReaderDetectionResult detection = await DetectAsync(
            path,
            await CreateReadDetectionOptionsAsync(path, options, cancellationToken).ConfigureAwait(false),
            cancellationToken).ConfigureAwait(false);
        detection = ResolveEncryptedOpenXmlDetection(path, options,
            detection, cancellationToken);
        bool hasHandler = TrySelectPathHandler(path, options, detection, cancellationToken, out ReaderHandlerDescriptor handler);
        return new HandlerDetectionResolution(hasHandler ? handler : null, detection);
    }

    private static async Task<HandlerDetectionResolution> ResolveStreamHandlerAsync(
        Stream stream,
        string? sourceName,
        ReaderOptions options,
        CancellationToken cancellationToken) {
        ReaderDetectionResult detection = await DetectAsync(
            stream,
            sourceName,
            await CreateReadDetectionOptionsAsync(stream, sourceName, options, cancellationToken).ConfigureAwait(false),
            cancellationToken).ConfigureAwait(false);
        detection = ResolveEncryptedOpenXmlDetection(stream, sourceName,
            options, detection, cancellationToken);
        bool hasHandler = TrySelectStreamHandler(stream, sourceName, options, detection, cancellationToken, out ReaderHandlerDescriptor handler);
        return new HandlerDetectionResolution(hasHandler ? handler : null, detection);
    }

    private static bool ValidateExtensionHandler(string path, ReaderHandlerDescriptor handler, ReaderOptions options,
        CancellationToken cancellationToken) {
        if (!IsProjectionEligible(handler, options, path) || handler.ExtensionValidationProbeStream == null || !handler.SupportsPathInput) return false;
        cancellationToken.ThrowIfCancellationRequested();
        using var stream = OpenPathForContentDetection(path);
        return handler.ExtensionValidationProbeStream(stream, path, options, cancellationToken);
    }

    private static FileStream OpenPathForContentDetection(string path) =>
        GetActiveHandlerRegistry().OpenPathForContentDetection?.Invoke(path)
        ?? new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);

    private static bool ValidateExtensionHandler(Stream stream, string? sourceName, ReaderHandlerDescriptor handler,
        ReaderOptions options, CancellationToken cancellationToken) {
        if (!IsProjectionEligible(handler, options, sourceName) || handler.ExtensionValidationProbeStream == null || !handler.SupportsStreamInput || !stream.CanSeek) return false;
        long position = stream.Position;
        try {
            cancellationToken.ThrowIfCancellationRequested();
            return handler.ExtensionValidationProbeStream(stream, sourceName, options, cancellationToken);
        } finally {
            stream.Position = position;
        }
    }

    private static ReaderDetectionOptions CreateDetectionOptions(ReaderOptions options) {
        return new ReaderDetectionOptions {
            Mode = options.DetectionMode,
            MaxProbeBytes = options.DetectionMaxProbeBytes,
            MaxContainerEntries = options.DetectionMaxContainerEntries,
            InspectContainers = options.DetectionInspectContainers
        };
    }

    private static ReaderDetectionResult DetectCore(
        Stream stream,
        string sourceName,
        ReaderDetectionOptions options,
        ReaderDetectionResult extensionResult) {
        long originalPosition = 0;
        bool restorePosition = stream.CanSeek;
        if (restorePosition) {
            originalPosition = stream.Position;
        }

        try {
            byte[] prefix = ReadDetectionPrefix(stream, options.MaxProbeBytes);
            DetectionCandidate candidate = ResolveOfficeNamedText(
                DetectContent(prefix, IsCutOff(stream, prefix, options.MaxProbeBytes)), extensionResult, prefix);
            bool zipContainer = candidate.Kind == ReaderInputKind.Zip && candidate.ContentExtension == null;
            bool containerInspected = false;

            if (zipContainer && options.InspectContainers && restorePosition) {
                DetectionCandidate containerCandidate = InspectZipContainer(
                    stream,
                    originalPosition,
                    options.MaxContainerEntries);
                containerInspected = true;
                if (containerCandidate.Kind != ReaderInputKind.Unknown) {
                    candidate = containerCandidate;
                }
            } else if (candidate.Kind == ReaderInputKind.Unknown && options.InspectContainers && IsOleCompound(prefix)) {
                candidate = restorePosition
                    ? InspectOfficeCompound(stream, originalPosition,
                        options.MaxContainerEntries)
                    : InspectOfficeCompound(prefix);
                containerInspected = true;
            } else if (candidate.Kind == ReaderInputKind.Unknown && options.InspectContainers && IsCabinet(prefix)) {
                candidate = restorePosition
                    ? InspectCabinetContainer(stream, originalPosition, options.MaxContainerEntries)
                    : InspectCabinetContainer(prefix, options.MaxContainerEntries);
                containerInspected = true;
            }

            candidate = ApplyContentEncryption(candidate, extensionResult, stream, originalPosition, restorePosition, prefix,
                options, zipContainer, CancellationToken.None);
            return BuildCombinedDetection(
                extensionResult,
                candidate,
                prefix.Length,
                containerInspected,
                options.Mode);
        } finally {
            if (restorePosition) {
                stream.Position = originalPosition;
            }
        }
    }

    private static async Task<ReaderDetectionResult> DetectCoreAsync(
        Stream stream,
        string sourceName,
        ReaderDetectionOptions options,
        ReaderDetectionResult extensionResult,
        CancellationToken cancellationToken) {
        long originalPosition = 0;
        bool restorePosition = stream.CanSeek;
        if (restorePosition) originalPosition = stream.Position;

        try {
            byte[] prefix = await ReadDetectionPrefixAsync(stream, options.MaxProbeBytes, cancellationToken).ConfigureAwait(false);
            DetectionCandidate candidate = ResolveOfficeNamedText(
                DetectContent(prefix, IsCutOff(stream, prefix, options.MaxProbeBytes)), extensionResult, prefix);
            bool zipContainer = candidate.Kind == ReaderInputKind.Zip && candidate.ContentExtension == null;
            bool containerInspected = false;
            if (zipContainer && options.InspectContainers && restorePosition) {
                DetectionCandidate containerCandidate = await InspectZipContainerAsync(
                    stream,
                    originalPosition,
                    options.MaxContainerEntries,
                    cancellationToken).ConfigureAwait(false);
                containerInspected = true;
                if (containerCandidate.Kind != ReaderInputKind.Unknown) candidate = containerCandidate;
            } else if (candidate.Kind == ReaderInputKind.Unknown && options.InspectContainers && IsOleCompound(prefix)) {
                candidate = restorePosition
                    ? InspectOfficeCompound(stream, originalPosition,
                        options.MaxContainerEntries, cancellationToken)
                    : InspectOfficeCompound(prefix);
                containerInspected = true;
            } else if (candidate.Kind == ReaderInputKind.Unknown && options.InspectContainers && IsCabinet(prefix)) {
                candidate = restorePosition
                    ? await InspectCabinetContainerAsync(
                        stream,
                        originalPosition,
                        options.MaxContainerEntries,
                        cancellationToken).ConfigureAwait(false)
                    : InspectCabinetContainer(prefix, options.MaxContainerEntries);
                containerInspected = true;
            }

            candidate = ApplyContentEncryption(candidate, extensionResult, stream, originalPosition, restorePosition, prefix,
                options, zipContainer, cancellationToken);
            return BuildCombinedDetection(extensionResult, candidate, prefix.Length, containerInspected, options.Mode);
        } finally {
            if (restorePosition) stream.Position = originalPosition;
        }
    }

    private static ReaderDetectionResult BuildExtensionDetection(string sourceName) {
        string extension = NormalizeExtension(TryGetExtension(sourceName));
        string routing = GetRoutingExtension(sourceName);
        bool conventionalName = extension.Length == 0 && routing.Length > 0;
        if (extension.Length > 0) extension = routing;
        ReaderInputKind extensionKind = extension.Length == 0 && !conventionalName ? ReaderInputKind.Unknown : DetectKind(sourceName);
        var evidence = extension.Length > 0
            ? new[] { "extension:" + extension }
            : conventionalName && extensionKind != ReaderInputKind.Unknown
                ? new[] { "file-name:" + ReaderLogicalPath.GetFileName(sourceName) }
                : Array.Empty<string>();

        return new ReaderDetectionResult {
            SourceName = sourceName,
            Extension = extension,
            ExtensionKind = extensionKind,
            ExtensionConfidence = extensionKind == ReaderInputKind.Unknown
                ? ReaderDetectionConfidence.None
                : ReaderDetectionConfidence.Medium,
            Kind = extensionKind,
            Confidence = extensionKind == ReaderInputKind.Unknown
                ? ReaderDetectionConfidence.None
                : ReaderDetectionConfidence.Medium,
            MediaType = GetMediaType(extension, extensionKind),
            Evidence = evidence
        };
    }

    private static ReaderDetectionResult BuildCombinedDetection(
        ReaderDetectionResult extensionResult,
        DetectionCandidate content,
        int inspectedBytes,
        bool containerInspected,
        ReaderDetectionMode mode) {
        var evidence = new List<string>(extensionResult.Evidence);
        evidence.AddRange(content.Evidence);
        if (content.Kind == ReaderInputKind.OneNote && MayBeCabinetNotebook(extensionResult)) {
            // A OneNote package is a Cabinet file, so the .cab extension does not contradict the notebook inside.
            extensionResult.ExtensionKind = ReaderInputKind.Unknown;
            extensionResult.ExtensionConfidence = ReaderDetectionConfidence.None;
            extensionResult.MediaType = null;
        }

        ReaderInputKind effectiveKind = extensionResult.ExtensionKind;
        ReaderDetectionConfidence effectiveConfidence = extensionResult.ExtensionConfidence;
        if (extensionResult.ExtensionKind == content.Kind &&
            content.Kind != ReaderInputKind.Unknown &&
            content.Confidence >= ReaderDetectionConfidence.Medium) {
            effectiveConfidence = ReaderDetectionConfidence.High;
        } else if (mode == ReaderDetectionMode.PreferContent &&
            (content.Kind != ReaderInputKind.Unknown || content.ContentExtension != null) &&
            content.Confidence >= ReaderDetectionConfidence.Medium) {
            effectiveKind = content.Kind;
            effectiveConfidence = content.Confidence;
        } else if (extensionResult.ExtensionKind == ReaderInputKind.Unknown && content.Kind != ReaderInputKind.Unknown) {
            effectiveKind = content.Kind;
            effectiveConfidence = content.Confidence;
        }

        bool useContentMediaType = content.Kind == effectiveKind &&
            content.MediaType != null &&
            (effectiveKind != extensionResult.ExtensionKind || effectiveKind == ReaderInputKind.Unknown ||
             (mode == ReaderDetectionMode.PreferContent && content.MediaTypeIsDeclared));
        string? effectiveMediaType = useContentMediaType
            ? content.MediaType
            : effectiveKind == extensionResult.ExtensionKind
                ? extensionResult.MediaType ?? GetMediaType(effectiveKind)
                : GetMediaType(effectiveKind);

        return new ReaderDetectionResult {
            SourceName = extensionResult.SourceName,
            Extension = extensionResult.Extension,
            ExtensionKind = extensionResult.ExtensionKind,
            ContentKind = content.Kind,
            ExtensionConfidence = extensionResult.ExtensionConfidence,
            ContentConfidence = content.Confidence,
            Kind = effectiveKind,
            Confidence = effectiveConfidence,
            MediaType = effectiveMediaType,
            ContentInspected = true,
            ContainerInspected = containerInspected,
            InspectedBytes = inspectedBytes,
            IsEncrypted = content.IsEncrypted,
            ContentExtension = content.ContentExtension,
            Evidence = evidence.ToArray()
        };
    }

    private static bool ShouldInspectContent(ReaderDetectionResult extensionResult, ReaderDetectionOptions options) {
        return options.Mode == ReaderDetectionMode.PreferContent ||
               (options.Mode == ReaderDetectionMode.ContentWhenUnknown &&
                (extensionResult.ExtensionKind == ReaderInputKind.Unknown ||
                 options.InspectContainers && MayBeCabinetNotebook(extensionResult)));
    }

    private static ReaderDetectionOptions NormalizeDetectionOptions(ReaderDetectionOptions? options) {
        ReaderDetectionOptions source = options ?? new ReaderDetectionOptions();
        return new ReaderDetectionOptions {
            Mode = Enum.IsDefined(typeof(ReaderDetectionMode), source.Mode)
                ? source.Mode
                : ReaderDetectionMode.PreferContent,
            MaxProbeBytes = Math.Min(ReaderOptions.MaxDetectionProbeBytes, Math.Max(1, source.MaxProbeBytes)),
            MaxContainerEntries = Math.Min(ReaderOptions.MaxDetectionContainerEntries, Math.Max(1, source.MaxContainerEntries)),
            InspectContainers = source.InspectContainers
        };
    }

    private static byte[] ReadDetectionPrefix(Stream stream, int maxBytes) {
        var buffer = new byte[ProbeBufferLength(stream, maxBytes)];
        int total = 0;
        while (total < buffer.Length) {
            int read = stream.Read(buffer, total, buffer.Length - total);
            if (read <= 0) break;
            total += read;
        }

        if (total == buffer.Length) return buffer;
        var exact = new byte[total];
        Array.Copy(buffer, exact, total);
        return exact;
    }

    /// <summary>Whether the input goes on after the inspected part, or may do so when its length is not known.</summary>
    private static bool IsCutOff(Stream stream, byte[] prefix, int maxBytes) {
        if (prefix.Length < maxBytes) return false;
        try {
            return !stream.CanSeek || stream.Position < stream.Length;
        } catch (NotSupportedException) {
            return true;
        }
    }

    // A seekable input shorter than the probe needs a buffer only as long as what remains of it.
    private static int ProbeBufferLength(Stream stream, int maxBytes) {
        if (!stream.CanSeek) return maxBytes;
        try {
            long remaining = stream.Length - stream.Position;
            return remaining <= 0 ? maxBytes : (int)Math.Min(maxBytes, remaining);
        } catch (NotSupportedException) {
            return maxBytes;
        }
    }

    private static async Task<byte[]> ReadDetectionPrefixAsync(
        Stream stream,
        int maxBytes,
        CancellationToken cancellationToken) {
        var buffer = new byte[ProbeBufferLength(stream, maxBytes)];
        int total = 0;
        while (total < buffer.Length) {
            int read = await stream.ReadAsync(buffer, total, buffer.Length - total, cancellationToken).ConfigureAwait(false);
            if (read <= 0) break;
            total += read;
        }

        if (total == buffer.Length) return buffer;
        var exact = new byte[total];
        Array.Copy(buffer, exact, total);
        return exact;
    }

    private static bool HasPalmEbookHeader(ReadOnlySpan<byte> prefix) {
        if (prefix.Length < 86) return false;
        ReadOnlySpan<byte> signature = prefix.Slice(60, 8);
        if (!signature.SequenceEqual("BOOKMOBI"u8) && !signature.SequenceEqual("TEXtREAd"u8)) return false;
        int records = BinaryPrimitives.ReadUInt16BigEndian(prefix.Slice(76, 2));
        uint firstRecord = BinaryPrimitives.ReadUInt32BigEndian(prefix.Slice(78, 4));
        return records > 0 && firstRecord >= 78 + 8 * records;
    }

    private static DetectionCandidate DetectContent(byte[] prefix, bool cutOff) {
        if (prefix.Length == 0) {
            return DetectionCandidate.Unknown("content:empty");
        }
        if (MatchSignature(prefix) is { } signature) {
            return signature;
        }
        if (prefix.Length >= 21 && prefix[0] == 0 && prefix[1] == 1 && prefix[2] == 0 && prefix[3] == 0 && prefix[19] == 0 &&
            Encoding.ASCII.GetString(prefix, 4, 15) is "Standard Jet DB" or "Standard ACE DB") {
            return DetectionCandidate.High(ReaderInputKind.Access, "application/msaccess", "signature:access");
        }
        if (HasPalmEbookHeader(prefix)) {
            return DetectionCandidate.High(ReaderInputKind.Mobi, "application/x-mobipocket-ebook", "signature:palm-ebook");
        }
        if (StartsWith(prefix, new byte[] { 0x49, 0x54, 0x53, 0x46 })) {
            return DetectionCandidate.High(ReaderInputKind.Chm, "application/vnd.ms-htmlhelp", "signature:itsf");
        }
        if (prefix.Length >= 16 && StartsWith(prefix, new byte[] { 65, 84, 38, 84, 70, 79, 82, 77 }) &&
            prefix[12] == 'D' && prefix[13] == 'J' && prefix[14] == 'V' && (prefix[15] == 'U' || prefix[15] == 'M')) {
            return DetectionCandidate.High(ReaderInputKind.DjVu, "image/vnd.djvu", "signature:djvu");
        }
        int iw44Offset = StartsWith(prefix, new byte[] { 65, 84, 38, 84 }) ? 4 : 0;
        if (prefix.Length >= iw44Offset + 12 && prefix[iw44Offset] == 'F' && prefix[iw44Offset + 1] == 'O' &&
            prefix[iw44Offset + 2] == 'R' && prefix[iw44Offset + 3] == 'M' &&
            (prefix[iw44Offset + 8] == 'P' || prefix[iw44Offset + 8] == 'B') &&
            prefix[iw44Offset + 9] == 'M' && prefix[iw44Offset + 10] == '4' && prefix[iw44Offset + 11] == '4') {
            return DetectionCandidate.High(ReaderInputKind.DjVu, "image/vnd.djvu", "signature:iw44");
        }
        if (StartsWith(prefix, new byte[] { 0xE4, 0x52, 0x5C, 0x7B, 0x8C, 0xD8, 0xA7, 0x4D, 0xAE, 0xB1, 0x53, 0x78, 0xD0, 0x29, 0x96, 0xD3 })) {
            return DetectionCandidate.High(ReaderInputKind.OneNote, "application/onenote", "signature:onenote-section");
        }
        if (StartsWith(prefix, new byte[] { 0xA1, 0x2F, 0xFF, 0x43, 0xD9, 0xEF, 0x76, 0x4C, 0x9E, 0xE2, 0x10, 0xEA, 0x57, 0x22, 0x76, 0x5F })) {
            return DetectionCandidate.High(ReaderInputKind.OneNote, "application/onenote", "signature:onenote-toc");
        }
        if (IsOleCompound(prefix)) {
            return DetectionCandidate.Unknown("signature:ole-compound");
        }
        if (IsCabinet(prefix)) {
            return DetectionCandidate.Unknown("signature:cabinet");
        }
        if (IndexOfAscii(prefix, "%PDF-", Math.Min(prefix.Length, 1024)) >= 0) {
            return DetectionCandidate.High(ReaderInputKind.Pdf, "application/pdf", "signature:pdf");
        }
        if (StartsWith(prefix, new byte[] { 0x50, 0x4B, 0x03, 0x04 }) ||
            StartsWith(prefix, new byte[] { 0x50, 0x4B, 0x05, 0x06 }) ||
            StartsWith(prefix, new byte[] { 0x50, 0x4B, 0x07, 0x08 })) {
            return DetectionCandidate.High(ReaderInputKind.Zip, "application/zip", "signature:zip");
        }
        if (StartsWith(prefix, new byte[] { 0x78, 0x9F, 0x3E, 0x22 })) {
            return DetectionCandidate.High(ReaderInputKind.Email, "application/ms-tnef", "signature:tnef");
        }
        string? text = DecodeTextPrefix(prefix);
        if (text == null) {
            return DetectionCandidate.Unknown("content:binary");
        }

        string trimmed = text.TrimStart('\uFEFF', ' ', '\t', '\r', '\n');
        string lower = trimmed.Length > 4096 ? trimmed.Substring(0, 4096).ToLowerInvariant() : trimmed.ToLowerInvariant();
        int contentLineStart = text.Length > 0 && text[0] == '\uFEFF' ? 1 : 0;
        while (contentLineStart < text.Length &&
               (text[contentLineStart] == '\r' || text[contentLineStart] == '\n')) {
            contentLineStart++;
        }
        string contentLineText = text.Substring(contentLineStart);
        string contentLineLower = contentLineText.Length > 4096
            ? contentLineText.Substring(0, 4096).ToLowerInvariant()
            : contentLineText.ToLowerInvariant();
        if (StartsWithContentLineRoot(contentLineLower, "begin:vcalendar")) {
            return DetectionCandidate.High(ReaderInputKind.Calendar, "text/calendar", "text:icalendar-root");
        }
        if (StartsWithContentLineRoot(contentLineLower, "begin:vcard")) {
            return DetectionCandidate.High(ReaderInputKind.VCard, "text/vcard", "text:vcard-root");
        }
        if (LooksLikeMailbox(trimmed)) {
            return DetectionCandidate.High(ReaderInputKind.Email, "application/mbox", "text:mbox-envelope", contentExtension: ".mbox");
        }
        if (LooksLikeEmailMessage(trimmed)) {
            return DetectionCandidate.High(ReaderInputKind.Email, "message/rfc822", "text:rfc-message-headers");
        }
        if (LooksLikeWebArchive(trimmed)) {
            return DetectionCandidate.High(ReaderInputKind.Html, "multipart/related", "text:web-archive-headers", contentExtension: ".mht");
        }
        if (lower.StartsWith("{\\rtf", StringComparison.Ordinal)) {
            return DetectionCandidate.High(ReaderInputKind.Rtf, "application/rtf", "signature:rtf");
        }
        if (StartsWithHtmlRoot(lower)) {
            return DetectionCandidate.High(ReaderInputKind.Html, "text/html", "text:html-root");
        }
        if (ReaderSourceCodeLanguages.TryGetExtensionFromShebang(text, out string scriptExtension)) {
            return DetectionCandidate.Low(ReaderInputKind.Text, "text/plain", ShebangEvidencePrefix + scriptExtension);
        }
        string xmlProbe = trimmed;
        if (TryGetXmlRoot(xmlProbe, out string qualifiedRootName, out string rootTag, out string xmlDocumentType)) {
            int prefixSeparator = qualifiedRootName.IndexOf(':');
            string localRootName = prefixSeparator >= 0 ? qualifiedRootName.Substring(prefixSeparator + 1) : qualifiedRootName;
            bool hasResolvedNamespace = TryResolveXmlRootNamespace(
                qualifiedRootName, rootTag, xmlDocumentType, out string rootNamespace);
            if (hasResolvedNamespace && xmlDocumentType.Length == 0) {
                if (localRootName == "document" && rootNamespace == "urn:oasis:names:tc:opendocument:xmlns:office:1.0") {
                    return DetectionCandidate.High(ReaderInputKind.OpenDocument, "application/xml", "text:flat-opendocument-root");
                }
                if (localRootName == "Workbook" && rootNamespace == "urn:schemas-microsoft-com:office:spreadsheet") {
                    return DetectionCandidate.High(ReaderInputKind.Excel, "application/vnd.ms-excel", "text:spreadsheet-xml-root");
                }
                if (localRootName == "wordDocument" && rootNamespace == "http://schemas.microsoft.com/office/word/2003/wordml") {
                    return DetectionCandidate.High(ReaderInputKind.Word, "application/msword", "text:wordml-2003-root");
                }
                if (localRootName == "package" && rootNamespace == FlatOpcPackageNamespace && ContainsFlatOpcWordMainPart(xmlProbe)) {
                    return DetectionCandidate.High(ReaderInputKind.Word, "application/xml", "text:flat-opc-word-main-part");
                }
            }
            if (qualifiedRootName == "opml" && hasResolvedNamespace && rootNamespace.Length == 0) {
                return DetectionCandidate.High(ReaderInputKind.Opml, "text/x-opml", "text:opml-root");
            }
            if ((localRootName == "article" || localRootName == "book") &&
                hasResolvedNamespace &&
                (rootNamespace == "http://docbook.org/ns/docbook" ||
                 prefixSeparator < 0 && rootNamespace.Length == 0 && HasDocBook45DocumentType(xmlDocumentType, localRootName))) {
                return DetectionCandidate.High(ReaderInputKind.DocBook, "application/docbook+xml", "text:docbook-root");
            }
            if (hasResolvedNamespace && localRootName == "FictionBook" && rootNamespace == "http://www.gribuser.ru/xml/fictionbook/2.0") {
                return DetectionCandidate.High(ReaderInputKind.Fb2, "application/x-fictionbook+xml", "text:fictionbook-root");
            }
            if (localRootName == "html" && (hasResolvedNamespace && rootNamespace == "http://www.w3.org/1999/xhtml" ||
                prefixSeparator < 0 && xmlDocumentType.StartsWith("<!DOCTYPE html", StringComparison.Ordinal))) {
                return DetectionCandidate.High(ReaderInputKind.Html, "application/xhtml+xml", "text:xhtml-root");
            }
        }
        if (lower.StartsWith("<?xml", StringComparison.Ordinal)) {
            return DetectionCandidate.Medium(ReaderInputKind.Xml, "application/xml", "text:xml-declaration");
        }
        if (LooksLikeJson(trimmed, cutOff)) {
            return DetectionCandidate.Medium(ReaderInputKind.Json, "application/json", "text:json-leading-token");
        }
        if (LooksLikeMarkdown(trimmed)) {
            return DetectionCandidate.Medium(ReaderInputKind.Markdown, "text/markdown", "text:markdown-marker");
        }
        if (trimmed.StartsWith("<", StringComparison.Ordinal) && LooksLikeXmlRoot(trimmed, qualifiedRootName, rootTag, cutOff)) {
            return DetectionCandidate.Low(ReaderInputKind.Xml, "application/xml", "text:xml-root");
        }

        return DetectionCandidate.Low(ReaderInputKind.Text, "text/plain", "content:mostly-text");
    }

    // A longer name, such as htmlReport or html:root, is the root of another XML format.
    private static bool StartsWithHtmlRoot(string value) {
        const string docType = "<!doctype";
        int position = 0;
        if (value.StartsWith(docType, StringComparison.Ordinal)) {
            position = docType.Length;
            while (position < value.Length && char.IsWhiteSpace(value[position])) position++;
            if (position == docType.Length) return false;
        } else if (value.StartsWith("<", StringComparison.Ordinal)) {
            position = 1;
        }
        if (position == 0 || string.CompareOrdinal(value, position, "html", 0, 4) != 0) return false;
        position += 4;
        return position == value.Length || char.IsWhiteSpace(value[position]) || value[position] is '>' or '/' or '[';
    }

    private static bool StartsWithContentLineRoot(string value, string root) {
        if (!value.StartsWith(root, StringComparison.Ordinal)) return false;
        return value.Length == root.Length || value[root.Length] == '\r' || value[root.Length] == '\n';
    }

    private static bool TryGetXmlRoot(string value, out string qualifiedName, out string rootTag, out string documentType) {
        qualifiedName = string.Empty;
        rootTag = string.Empty;
        documentType = string.Empty;
        string discoveredDocumentType = string.Empty;
        int position = 0;
        SkipWhitespace();
        while (position < value.Length) {
            if (StartsWithAt("<?")) {
                int end = value.IndexOf("?>", position + 2, StringComparison.Ordinal);
                if (end < 0) return false;
                position = end + 2;
            } else if (StartsWithAt("<!--")) {
                int end = value.IndexOf("-->", position + 4, StringComparison.Ordinal);
                if (end < 0) return false;
                position = end + 3;
            } else if (StartsWithAt("<!DOCTYPE")) {
                if (!SkipDocumentType()) return false;
            } else {
                break;
            }
            SkipWhitespace();
        }

        if (position >= value.Length || value[position] != '<' || position + 1 >= value.Length ||
            value[position + 1] == '!' || value[position + 1] == '?' || value[position + 1] == '/') return false;
        int nameStart = position + 1;
        int nameEnd = nameStart;
        while (nameEnd < value.Length && !char.IsWhiteSpace(value[nameEnd]) && value[nameEnd] != '>' && value[nameEnd] != '/') nameEnd++;
        if (nameEnd == nameStart) return false;
        int tagEnd = FindMarkupEnd(position + 1);
        if (tagEnd < 0) return false;
        qualifiedName = value.Substring(nameStart, nameEnd - nameStart);
        rootTag = value.Substring(position, tagEnd - position + 1);
        documentType = discoveredDocumentType;
        return true;

        bool StartsWithAt(string marker) => value.IndexOf(marker, position, StringComparison.Ordinal) == position;
        void SkipWhitespace() {
            while (position < value.Length && char.IsWhiteSpace(value[position])) position++;
        }
        bool SkipDocumentType() {
            int bracketDepth = 0;
            char quote = '\0';
            for (int index = position + 9; index < value.Length; index++) {
                char current = value[index];
                if (quote != '\0') {
                    if (current == quote) quote = '\0';
                    continue;
                }
                if (current == '<' && index + 3 < value.Length && value[index + 1] == '!' &&
                    value[index + 2] == '-' && value[index + 3] == '-') {
                    int end = value.IndexOf("-->", index + 4, StringComparison.Ordinal);
                    if (end < 0) return false;
                    index = end + 2;
                } else if (current == '<' && index + 1 < value.Length && value[index + 1] == '?') {
                    int end = value.IndexOf("?>", index + 2, StringComparison.Ordinal);
                    if (end < 0) return false;
                    index = end + 1;
                } else if (current == '\'' || current == '"') quote = current;
                else if (current == '[') bracketDepth++;
                else if (current == ']') bracketDepth = Math.Max(0, bracketDepth - 1);
                else if (current == '>' && bracketDepth == 0) {
                    discoveredDocumentType = value.Substring(position, index - position + 1);
                    position = index + 1;
                    return true;
                }
            }
            return false;
        }
        int FindMarkupEnd(int start) {
            char quote = '\0';
            for (int index = start; index < value.Length; index++) {
                char current = value[index];
                if (quote != '\0') {
                    if (current == quote) quote = '\0';
                } else if (current == '\'' || current == '"') quote = current;
                else if (current == '>') return index;
            }
            return -1;
        }
    }

    private static bool HasDocBook45DocumentType(string documentType, string rootName) {
        const string publicId = "-//OASIS//DTD DocBook XML V4.5//EN";
        const string systemId = "http://www.oasis-open.org/docbook/xml/4.5/docbookx.dtd";
        if (!documentType.StartsWith("<!DOCTYPE", StringComparison.Ordinal)) return false;

        int position = 9;
        SkipWhitespace();
        if (!TryReadToken(out string declaredRoot) || !string.Equals(declaredRoot, rootName, StringComparison.Ordinal)) return false;
        SkipWhitespace();
        if (!TryReadToken(out string externalIdKind)) return false;
        SkipWhitespace();
        if (string.Equals(externalIdKind, "SYSTEM", StringComparison.Ordinal)) {
            return TryReadQuoted(out string declaredSystemId) && string.Equals(declaredSystemId, systemId, StringComparison.Ordinal);
        }
        if (!string.Equals(externalIdKind, "PUBLIC", StringComparison.Ordinal) ||
            !TryReadQuoted(out string declaredPublicId) || !string.Equals(declaredPublicId, publicId, StringComparison.Ordinal)) return false;
        SkipWhitespace();
        return TryReadQuoted(out string publicSystemId) && string.Equals(publicSystemId, systemId, StringComparison.Ordinal);

        void SkipWhitespace() {
            while (position < documentType.Length && char.IsWhiteSpace(documentType[position])) position++;
        }
        bool TryReadToken(out string token) {
            int start = position;
            while (position < documentType.Length && !char.IsWhiteSpace(documentType[position]) &&
                   documentType[position] != '[' && documentType[position] != '>') position++;
            token = documentType.Substring(start, position - start);
            return position > start;
        }
        bool TryReadQuoted(out string value) {
            value = string.Empty;
            if (position >= documentType.Length || (documentType[position] != '\'' && documentType[position] != '"')) return false;
            char quote = documentType[position++];
            int start = position;
            while (position < documentType.Length && documentType[position] != quote) position++;
            if (position >= documentType.Length) return false;
            value = documentType.Substring(start, position - start);
            position++;
            return true;
        }
    }

    /// <summary>Word and Excel write web archives with MIME headers but without a sender, recipient or subject.</summary>
    private static bool LooksLikeWebArchive(string text) {
        if (!text.StartsWith("MIME-Version:", StringComparison.OrdinalIgnoreCase)) return false;
        int headersEnd = text.Replace("\r\n", "\n").IndexOf("\n\n", StringComparison.Ordinal);
        return headersEnd > 0 && text.Replace("\r\n", "\n").Substring(0, headersEnd).Split('\n').Any(static line =>
            line.StartsWith("Content-Type:", StringComparison.OrdinalIgnoreCase) &&
            line.Substring("Content-Type:".Length).TrimStart().StartsWith("multipart/related", StringComparison.OrdinalIgnoreCase));
    }

    private static bool LooksLikeEmailMessage(string text) {
        string normalized = text.Replace("\r\n", "\n");
        string[] lines = normalized.Split('\n');
        int recognizedHeaders = 0;
        bool hasAddressHeader = false;
        bool hasMessageHeader = false;

        for (int index = 0; index < lines.Length && index < 256; index++) {
            string line = lines[index];
            if (index == 0 && line.StartsWith("From ", StringComparison.Ordinal)) {
                hasMessageHeader = true;
                continue;
            }
            if (line.Length == 0) break;
            if ((line[0] == ' ' || line[0] == '\t') && recognizedHeaders > 0) continue;

            int colon = line.IndexOf(':');
            if (colon <= 0 || colon > 64) return false;
            string name = line.Substring(0, colon).Trim();
            if (string.Equals(name, "From", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(name, "Sender", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(name, "To", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(name, "Cc", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(name, "Bcc", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(name, "Reply-To", StringComparison.OrdinalIgnoreCase)) {
                recognizedHeaders++;
                hasAddressHeader = true;
            } else if (string.Equals(name, "Date", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(name, "Subject", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(name, "Message-ID", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(name, "MIME-Version", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(name, "Content-Type", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(name, "Content-Transfer-Encoding", StringComparison.OrdinalIgnoreCase)) {
                recognizedHeaders++;
                hasMessageHeader = true;
            }
        }

        return recognizedHeaders >= 2 && hasAddressHeader && hasMessageHeader;
    }

    private static DetectionCandidate? MatchContainerEntry(string name) {
        return name switch {
            "word/document.xml" => DetectionCandidate.High(ReaderInputKind.Word, "application/vnd.openxmlformats-officedocument.wordprocessingml.document", "container:word/document.xml"),
            "xl/workbook.xml" => DetectionCandidate.High(ReaderInputKind.Excel, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", "container:xl/workbook.xml"),
            "xl/workbook.bin" => DetectionCandidate.High(ReaderInputKind.Excel, "application/vnd.ms-excel.sheet.binary.macroEnabled.12", "container:xl/workbook.bin"),
            "ppt/presentation.xml" => DetectionCandidate.High(ReaderInputKind.PowerPoint, "application/vnd.openxmlformats-officedocument.presentationml.presentation", "container:ppt/presentation.xml"),
            "visio/document.xml" => DetectionCandidate.High(ReaderInputKind.Visio, "application/vnd.ms-visio.drawing.main+xml", "container:visio/document.xml"),
            _ => null
        };
    }

    private static bool LooksLikeMarkdown(string text) {
        if (text.StartsWith("# ", StringComparison.Ordinal) ||
            text.StartsWith("## ", StringComparison.Ordinal) ||
            text.StartsWith("```", StringComparison.Ordinal)) {
            return true;
        }

        return text.IndexOf("\n# ", StringComparison.Ordinal) >= 0 ||
               text.IndexOf("\n## ", StringComparison.Ordinal) >= 0 ||
               text.IndexOf("\n```", StringComparison.Ordinal) >= 0;
    }

    private static string? DecodeTextPrefix(byte[] bytes) {
        if (StartsWith(bytes, new byte[] { 0xFF, 0xFE, 0x00, 0x00 })) return Encoding.UTF32.GetString(bytes);
        if (StartsWith(bytes, new byte[] { 0x00, 0x00, 0xFE, 0xFF })) return new UTF32Encoding(true, true).GetString(bytes);
        if (StartsWith(bytes, new byte[] { 0xFF, 0xFE })) return Encoding.Unicode.GetString(bytes);
        if (StartsWith(bytes, new byte[] { 0xFE, 0xFF })) return Encoding.BigEndianUnicode.GetString(bytes);
        if (StartsWith(bytes, new byte[] { 0x3C, 0x00, 0x00, 0x00 })) return new UTF32Encoding(false, false).GetString(bytes);
        if (StartsWith(bytes, new byte[] { 0x00, 0x00, 0x00, 0x3C })) return new UTF32Encoding(true, false).GetString(bytes);
        if (bytes.Length >= 4 && bytes[0] == 0x3C && bytes[1] == 0x00 && bytes[3] == 0x00)
            return Encoding.Unicode.GetString(bytes);
        if (bytes.Length >= 4 && bytes[0] == 0x00 && bytes[1] == 0x3C && bytes[2] == 0x00)
            return Encoding.BigEndianUnicode.GetString(bytes);

        int zeroCount = 0;
        int controlCount = 0;
        for (int index = 0; index < bytes.Length; index++) {
            byte value = bytes[index];
            if (value == 0) zeroCount++;
            else if (value < 0x09 || (value > 0x0D && value < 0x20 && value != 0x1B)) controlCount++;
        }
        // Compressed data holds about one control byte in ten. Text holds almost none besides the ESC of colored logs.
        if (zeroCount > bytes.Length / 8 || controlCount > Math.Max(2, bytes.Length / 32)) {
            return null;
        }

        return Encoding.UTF8.GetString(bytes);
    }

    private static bool StartsWith(byte[] source, byte[] signature) {
        if (source.Length < signature.Length) return false;
        for (int index = 0; index < signature.Length; index++) {
            if (source[index] != signature[index]) return false;
        }
        return true;
    }

    private static int IndexOfAscii(byte[] source, string value, int limit) {
        byte[] pattern = Encoding.ASCII.GetBytes(value);
        int last = Math.Min(source.Length, limit) - pattern.Length;
        for (int index = 0; index <= last; index++) {
            int patternIndex = 0;
            while (patternIndex < pattern.Length && source[index + patternIndex] == pattern[patternIndex]) {
                patternIndex++;
            }
            if (patternIndex == pattern.Length) return index;
        }
        return -1;
    }

    private static bool ReadExact(Stream stream, byte[] buffer, int offset, int count) {
        int total = 0;
        while (total < count) {
            int read = stream.Read(buffer, offset + total, count - total);
            if (read <= 0) return false;
            total += read;
        }
        return true;
    }

    private static async Task<bool> ReadExactAsync(
        Stream stream,
        byte[] buffer,
        int offset,
        int count,
        CancellationToken cancellationToken) {
        int total = 0;
        while (total < count) {
            int read = await stream.ReadAsync(buffer, offset + total, count - total, cancellationToken).ConfigureAwait(false);
            if (read <= 0) return false;
            total += read;
        }
        return true;
    }

    private static ushort ReadUInt16(byte[] bytes, int offset) {
        return (ushort)(bytes[offset] | (bytes[offset + 1] << 8));
    }

    private static uint ReadUInt32(byte[] bytes, int offset) {
        return (uint)(bytes[offset] |
                      (bytes[offset + 1] << 8) |
                      (bytes[offset + 2] << 16) |
                      (bytes[offset + 3] << 24));
    }

    private static string? GetMediaType(ReaderInputKind kind) {
        return kind switch {
            ReaderInputKind.Word => "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            ReaderInputKind.Excel => "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            ReaderInputKind.PowerPoint => "application/vnd.openxmlformats-officedocument.presentationml.presentation",
            ReaderInputKind.Markdown => "text/markdown",
            ReaderInputKind.Pdf => "application/pdf",
            ReaderInputKind.DjVu => "image/vnd.djvu",
            ReaderInputKind.Email => "message/rfc822",
            ReaderInputKind.Calendar => "text/calendar",
            ReaderInputKind.VCard => "text/vcard",
            ReaderInputKind.Opml => "text/x-opml",
            ReaderInputKind.DocBook => "application/docbook+xml",
            ReaderInputKind.OneNote => "application/onenote",
            ReaderInputKind.IWork => "application/octet-stream",
            ReaderInputKind.Publisher => "application/x-mspublisher",
            ReaderInputKind.Text => "text/plain",
            ReaderInputKind.Csv => "text/csv",
            ReaderInputKind.Json => "application/json",
            ReaderInputKind.Xml => "application/xml",
            ReaderInputKind.Html => "text/html",
            ReaderInputKind.Access => "application/msaccess",
            ReaderInputKind.Chm => "application/vnd.ms-htmlhelp",
            ReaderInputKind.Zip => "application/zip",
            ReaderInputKind.Epub => "application/epub+zip",
            ReaderInputKind.Mobi => "application/x-mobipocket-ebook",
            ReaderInputKind.Comic => "application/vnd.comicbook+zip",
            ReaderInputKind.Fb2 => "application/x-fictionbook+xml",
            ReaderInputKind.Project => "application/vnd.ms-project",
            ReaderInputKind.Visio => "application/vnd.ms-visio.drawing.main+xml",
            ReaderInputKind.Yaml => "application/yaml",
            ReaderInputKind.Toml => "application/toml",
            ReaderInputKind.Rtf => "application/rtf",
            _ => null
        };
    }

    private static string? GetMediaType(string extension, ReaderInputKind kind) {
        return extension switch {
            ".docm" => "application/vnd.ms-word.document.macroEnabled.12",
            ".dotx" => "application/vnd.openxmlformats-officedocument.wordprocessingml.template",
            ".dotm" => "application/vnd.ms-word.template.macroEnabled.12",
            ".doc" or ".dot" => "application/msword",
            ".xlsm" => "application/vnd.ms-excel.sheet.macroEnabled.12",
            ".xltx" => "application/vnd.openxmlformats-officedocument.spreadsheetml.template",
            ".xltm" => "application/vnd.ms-excel.template.macroEnabled.12",
            ".xlam" => "application/vnd.ms-excel.addin.macroEnabled.12",
            ".xlsb" => "application/vnd.ms-excel.sheet.binary.macroEnabled.12",
            ".xls" or ".xlt" or ".xla" or ".xlm" or ".xlw" => "application/vnd.ms-excel",
            ".pptm" => "application/vnd.ms-powerpoint.presentation.macroEnabled.12",
            ".potx" => "application/vnd.openxmlformats-officedocument.presentationml.template",
            ".potm" => "application/vnd.ms-powerpoint.template.macroEnabled.12",
            ".ppsx" => "application/vnd.openxmlformats-officedocument.presentationml.slideshow",
            ".ppsm" => "application/vnd.ms-powerpoint.slideshow.macroEnabled.12",
            ".ppam" => "application/vnd.ms-powerpoint.addin.macroEnabled.12",
            ".ppt" or ".pot" or ".pps" or ".ppa" => "application/vnd.ms-powerpoint",
            ".eml" => "message/rfc822",
            ".msg" => "application/vnd.ms-outlook",
            ".oft" => "application/vnd.ms-outlook",
            ".mbox" or ".mbx" => "application/mbox",
            ".tnef" => "application/ms-tnef",
            ".ics" => "text/calendar",
            ".vcs" => "text/x-vcalendar",
            ".vcf" or ".vcard" => "text/vcard",
            ".opml" => "text/x-opml",
            ".dbk" or ".docbook" => "application/docbook+xml",
            ".csv" => "text/csv",
            ".tsv" => "text/tab-separated-values",
            ".json" => "application/json",
            ".jsonc" => "application/jsonc",
            ".json5" => "application/json5",
            ".jsonl" or ".ndjson" => "application/x-ndjson",
            ".xml" => "application/xml",
            ".yml" or ".yaml" => "application/yaml",
            ".toml" => "application/toml",
            ".cb7" => "application/x-7z-compressed",
            ".cbt" => "application/x-tar",
            ".cbr" => "application/vnd.rar",
            ".odt" => "application/vnd.oasis.opendocument.text",
            ".ods" => "application/vnd.oasis.opendocument.spreadsheet",
            ".odp" => "application/vnd.oasis.opendocument.presentation",
            ".pages" => "application/vnd.apple.pages",
            ".numbers" => "application/vnd.apple.numbers",
            ".key" => "application/vnd.apple.keynote",
            _ => GetMediaType(kind)
        };
    }

    private static ReaderInputKind NormalizeBuiltInDispatchKind(ReaderInputKind kind) {
        return kind switch {
            ReaderInputKind.Csv or
            ReaderInputKind.Json or
            ReaderInputKind.Xml or
            ReaderInputKind.Html or
            ReaderInputKind.Yaml or
            ReaderInputKind.Toml or
            ReaderInputKind.Rtf => ReaderInputKind.Text,
            ReaderInputKind.Word or
            ReaderInputKind.Excel or
            ReaderInputKind.PowerPoint or
            ReaderInputKind.Markdown or
            ReaderInputKind.Pdf or
            ReaderInputKind.Email or
            ReaderInputKind.Calendar or
            ReaderInputKind.VCard or
            ReaderInputKind.Text => kind,
            _ => ReaderInputKind.Unknown
        };
    }

    private sealed class DetectionCandidate {
        public DetectionCandidate(
            ReaderInputKind kind,
            ReaderDetectionConfidence confidence,
            string? mediaType,
            IReadOnlyList<string> evidence,
            bool mediaTypeIsDeclared = false,
            bool isEncrypted = false,
            string? contentExtension = null) {
            Kind = kind;
            Confidence = confidence;
            MediaType = mediaType;
            Evidence = evidence;
            MediaTypeIsDeclared = mediaTypeIsDeclared;
            IsEncrypted = isEncrypted;
            ContentExtension = contentExtension;
        }

        public ReaderInputKind Kind { get; }
        public ReaderDetectionConfidence Confidence { get; }
        public string? MediaType { get; }
        public IReadOnlyList<string> Evidence { get; }
        public bool MediaTypeIsDeclared { get; }
        public bool IsEncrypted { get; }
        public string? ContentExtension { get; }

        /// <summary>A format recognized by its bytes and read by the handler that owns <paramref name="extension"/>.</summary>
        public static DetectionCandidate Signature(ReaderInputKind kind, string extension, string mediaType) =>
            High(kind, mediaType, "signature:" + extension.Substring(1), contentExtension: extension);

        /// <summary>Returns this candidate with a different kind, keeping its evidence and encryption state.</summary>
        public DetectionCandidate WithKind(ReaderInputKind kind, ReaderDetectionConfidence confidence, string? mediaType) =>
            new DetectionCandidate(kind, confidence, mediaType, Evidence, mediaTypeIsDeclared: false, IsEncrypted);

        /// <summary>Returns this candidate marked encrypted, with the evidence token that found the encryption.</summary>
        public DetectionCandidate WithEncryption(string evidence) =>
            new DetectionCandidate(Kind, Confidence, MediaType, Evidence.Concat(new[] { evidence }).ToArray(),
                MediaTypeIsDeclared, isEncrypted: true, ContentExtension);

        public static DetectionCandidate Unknown(string evidence) =>
            new DetectionCandidate(ReaderInputKind.Unknown, ReaderDetectionConfidence.None, null, new[] { evidence });

        public static DetectionCandidate Low(ReaderInputKind kind, string mediaType, string evidence) =>
            new DetectionCandidate(kind, ReaderDetectionConfidence.Low, mediaType, new[] { evidence });

        public static DetectionCandidate Medium(ReaderInputKind kind, string mediaType, string evidence) =>
            new DetectionCandidate(kind, ReaderDetectionConfidence.Medium, mediaType, new[] { evidence });

        public static DetectionCandidate High(
            ReaderInputKind kind,
            string mediaType,
            string evidence,
            bool mediaTypeIsDeclared = false,
            string? contentExtension = null) =>
            new DetectionCandidate(
                kind,
                ReaderDetectionConfidence.High,
                mediaType,
                new[] { evidence },
                mediaTypeIsDeclared,
                contentExtension: contentExtension);
    }

    private sealed class HandlerDetectionResolution {
        public HandlerDetectionResolution(ReaderHandlerDescriptor? handler, ReaderDetectionResult detection) {
            Handler = handler;
            Detection = detection ?? throw new ArgumentNullException(nameof(detection));
        }

        public ReaderHandlerDescriptor? Handler { get; }
        public ReaderDetectionResult Detection { get; }
    }
}
