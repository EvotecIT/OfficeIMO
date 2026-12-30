namespace OfficeIMO.Reader;

internal sealed class ReaderHandlerRegistry {
    private readonly Dictionary<string, ReaderHandlerDescriptor> _handlersById = new Dictionary<string, ReaderHandlerDescriptor>(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, string> _handlerIdByExtension = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
    private readonly HashSet<string> _fallbackHandlerIds = new(StringComparer.OrdinalIgnoreCase);
    private readonly object _sync = new object();

    public void Register(ReaderHandlerRegistration registration, bool replaceExisting, bool fallback = false) {
        ReaderHandlerDescriptor handler = ReaderHandlerDescriptor.Create(registration);

        lock (_sync) {
            if (fallback) {
                if (_handlersById.ContainsKey(handler.Id) || handler.Extensions.Any(_handlerIdByExtension.ContainsKey)) return;
                _fallbackHandlerIds.Add(handler.Id);
            } else {
                if (!replaceExisting) ValidateNoConflicts(handler.Id, handler.Extensions);
                RemoveConflicts(handler.Id, handler.Extensions);
            }

            _handlersById[handler.Id] = handler;
            foreach (string extension in handler.Extensions) {
                _handlerIdByExtension[extension] = handler.Id;
            }

        }
    }

    public ReaderHandlerRegistrySnapshot CaptureSnapshot() {
        lock (_sync) {
            return new ReaderHandlerRegistrySnapshot(
                new Dictionary<string, ReaderHandlerDescriptor>(_handlersById, StringComparer.OrdinalIgnoreCase),
                new Dictionary<string, string>(_handlerIdByExtension, StringComparer.OrdinalIgnoreCase));
        }
    }

    private void ValidateNoConflicts(string handlerId, IReadOnlyList<string> extensions) {
        if (_handlersById.ContainsKey(handlerId) && !_fallbackHandlerIds.Contains(handlerId)) {
            throw new InvalidOperationException($"Handler '{handlerId}' is already registered.");
        }

        foreach (string extension in extensions) {
            if (_handlerIdByExtension.TryGetValue(extension, out string? owner) && !_fallbackHandlerIds.Contains(owner)) {
                throw new InvalidOperationException($"Extension '{extension}' is already handled by a configured reader.");
            }
        }
    }

    private void RemoveConflicts(string handlerId, IReadOnlyList<string> extensions) {
        var toRemove = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        if (_handlersById.ContainsKey(handlerId)) {
            toRemove.Add(handlerId);
        }

        foreach (string extension in extensions) {
            if (_handlerIdByExtension.TryGetValue(extension, out string? existingHandlerId)) {
                toRemove.Add(existingHandlerId);
            }
        }

        foreach (string existingHandlerId in toRemove) {
            RemoveUnsafe(existingHandlerId);
        }
    }

    private bool RemoveUnsafe(string handlerId) {
        if (!_handlersById.TryGetValue(handlerId, out ReaderHandlerDescriptor? existing)) {
            return false;
        }

        _handlersById.Remove(handlerId);
        _fallbackHandlerIds.Remove(handlerId);
        foreach (string extension in existing.Extensions) {
            if (_handlerIdByExtension.TryGetValue(extension, out string? current) &&
                string.Equals(current, handlerId, StringComparison.OrdinalIgnoreCase)) {
                _handlerIdByExtension.Remove(extension);
            }
        }

        return true;
    }
}

internal sealed class ReaderHandlerRegistrySnapshot {
    private readonly IReadOnlyDictionary<string, ReaderHandlerDescriptor> _handlersById;
    private readonly IReadOnlyDictionary<string, string> _handlerIdByExtension;
    internal IReadOnlyList<string> CompoundExtensions { get; }

    public ReaderHandlerRegistrySnapshot(
        IReadOnlyDictionary<string, ReaderHandlerDescriptor> handlersById,
        IReadOnlyDictionary<string, string> handlerIdByExtension) {
        _handlersById = handlersById;
        _handlerIdByExtension = handlerIdByExtension;
        CompoundExtensions = handlerIdByExtension.Keys.Where(extension => extension.IndexOf('.', 1) >= 0)
            .OrderByDescending(extension => extension.Length).ToArray();
    }

    public IReadOnlyList<ReaderHandlerDescriptor> Handlers => _handlersById.Values
        .OrderBy(static handler => handler.Id, StringComparer.Ordinal)
        .ToArray();

    internal Func<string, FileStream>? OpenPathForContentDetection => _handlersById.Values
        .OrderBy(static handler => handler.Id, StringComparer.Ordinal)
        .Select(static handler => handler.OpenPathForContentDetection)
        .FirstOrDefault(static opener => opener != null);

    public IReadOnlyList<string> Extensions => _handlerIdByExtension.Keys
        .OrderBy(static extension => extension, StringComparer.Ordinal)
        .ToArray();

    public bool TryResolve(string extension, out ReaderHandlerDescriptor handler) {
        handler = null!;
        if (string.IsNullOrWhiteSpace(extension) ||
            !_handlerIdByExtension.TryGetValue(extension, out string? handlerId) ||
            !_handlersById.TryGetValue(handlerId, out ReaderHandlerDescriptor? resolved)) {
            return false;
        }

        handler = resolved;
        return true;
    }

    public bool TryResolveByKind(ReaderInputKind kind, bool pathInput, out ReaderHandlerDescriptor handler) {
        handler = null!;
        ReaderHandlerDescriptor? match = null;
        foreach (ReaderHandlerDescriptor candidate in _handlersById.Values.OrderBy(static item => item.Id, StringComparer.Ordinal)) {
            if (!candidate.UseDetectedKindFallback || candidate.Kind != kind) continue;
            bool supportsInput = pathInput ? candidate.SupportsPathInput : candidate.SupportsStreamInput;
            if (!supportsInput) continue;
            if (match != null) {
                return false;
            }
            match = candidate;
        }

        if (match == null) return false;
        handler = match;
        return true;
    }

    public bool TryProbeStream(
        Stream stream,
        string? sourceName,
        ReaderOptions options,
        CancellationToken cancellationToken,
        out ReaderHandlerDescriptor handler) {
        handler = null!;
        ReaderHandlerDescriptor? match = null;
        long position = stream.Position;
        foreach (ReaderHandlerDescriptor candidate in _handlersById.Values
                     .Where(static item => item.ProbeStream != null && item.SupportsStreamInput)
                     .OrderBy(static item => item.Id, StringComparer.Ordinal)) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!DocumentReaderEngine.IsProjectionEligible(candidate, options, sourceName)) continue;
            stream.Position = position;
            bool accepted = candidate.ProbeStream!(stream, sourceName, options, cancellationToken);
            if (!accepted) continue;
            if (match != null) {
                stream.Position = position;
                return false;
            }
            match = candidate;
        }
        stream.Position = position;
        if (match == null) return false;
        handler = match;
        return true;
    }
}

internal sealed class ReaderHandlerDescriptor {
    public bool SupportsTextAndMetadata { get; private set; }
    public IReadOnlyList<string> TextAndMetadataExtensions { get; private set; } = Array.Empty<string>();
    public IReadOnlyList<ReaderFormatQualification> FormatQualifications { get; private set; } = Array.Empty<ReaderFormatQualification>();
    public bool SupportsIncrementalPath { get; private set; }
    public bool SupportsIncrementalStream { get; private set; }
    public Func<Exception, string?>? ClassifyReadError { get; private set; }
    private const int MaximumInputLimitProbeBytes = 64 * 1024;

    private ReaderHandlerDescriptor(
        string id,
        string displayName,
        string? description,
        ReaderHandlerOrigin origin,
        ReaderInputKind kind,
        bool useDetectedKindFallback,
        IReadOnlyList<string> extensions,
        long? defaultMaxInputBytes,
        IReadOnlyDictionary<string, long> defaultMaxInputBytesByExtension,
        long? maxInputBytesCeiling,
        long? safeIngestionMaxInputBytes,
        int inputLimitProbeBytes,
        Func<ReadOnlyMemory<byte>, long?>? resolveMaxInputBytesFromPrefix,
        ReaderSourceHashBehavior sourceHashBehavior,
        ReaderWarningBehavior warningBehavior,
        bool deterministicOutput,
        bool acceptsOwnedSnapshot,
        Func<string, ReaderOptions, CancellationToken, IEnumerable<ReaderChunk>>? readPath,
        Func<Stream, string?, ReaderOptions, CancellationToken, IEnumerable<ReaderChunk>>? readStream,
        Func<string, ReaderOptions, CancellationToken, OfficeDocumentReadResult>? readDocumentPath,
        Func<string, ReaderOptions, CancellationToken, OfficeDocumentReadResult>? readDirectoryBundle,
        Func<Stream, string?, ReaderOptions, CancellationToken, OfficeDocumentReadResult>? readDocumentStream,
        Func<string, ReaderOptions, CancellationToken, Task<OfficeDocumentReadResult>>? readDocumentPathAsync,
        Func<Stream, string?, ReaderOptions, CancellationToken, Task<OfficeDocumentReadResult>>? readDocumentStreamAsync,
        Func<Stream, string?, ReaderOptions, CancellationToken, bool>? probeStream,
        Func<Stream, string?, ReaderOptions, CancellationToken, bool>? extensionValidationProbeStream,
        Func<string, FileStream>? openPathForContentDetection) {
        Id = id;
        DisplayName = displayName;
        Description = description;
        Origin = origin;
        Kind = kind;
        UseDetectedKindFallback = useDetectedKindFallback;
        Extensions = extensions;
        DefaultMaxInputBytes = defaultMaxInputBytes;
        DefaultMaxInputBytesByExtension = defaultMaxInputBytesByExtension;
        MaxInputBytesCeiling = maxInputBytesCeiling;
        SafeIngestionMaxInputBytes = safeIngestionMaxInputBytes;
        InputLimitProbeBytes = inputLimitProbeBytes;
        ResolveMaxInputBytesFromPrefix = resolveMaxInputBytesFromPrefix;
        SourceHashBehavior = sourceHashBehavior;
        WarningBehavior = warningBehavior;
        DeterministicOutput = deterministicOutput;
        // Native loaders receive the same remaining admission ceiling as Core's
        // initial guard, including when they reopen a path after detection.
        ReadPath = readPath == null ? null : (path, options, token) => readPath(path, WithNativeInputBudget(path, options), token);
        ReadStream = readStream == null ? null : (stream, name, options, token) =>
            readStream(PrepareReadStream(stream), name, WithNativeInputBudget(name, options), token);
        ReadDocumentPath = readDocumentPath == null ? null : (path, options, token) => readDocumentPath(path, WithNativeInputBudget(path, options), token);
        ReadDirectoryBundle = readDirectoryBundle == null ? null : (path, options, token) => readDirectoryBundle(path, WithNativeInputBudget(path, options), token);
        ReadDocumentStream = readDocumentStream == null ? null : (stream, name, options, token) =>
            readDocumentStream(PrepareReadStream(stream), name, WithNativeInputBudget(name, options), token);
        ReadDocumentPathAsync = readDocumentPathAsync == null ? null : (path, options, token) => readDocumentPathAsync(path, WithNativeInputBudget(path, options), token);
        ReadDocumentStreamAsync = readDocumentStreamAsync == null ? null : (stream, name, options, token) =>
            readDocumentStreamAsync(PrepareReadStream(stream), name, WithNativeInputBudget(name, options), token);
        ProbeStream = probeStream == null ? null : (stream, name, options, token) =>
            probeStream(ReaderInputLimits.MarkSnapshotExposed(stream), name, WithNativeInputBudget(name, options), token);
        ExtensionValidationProbeStream = extensionValidationProbeStream == null ? null : (stream, name, options, token) =>
            extensionValidationProbeStream(ReaderInputLimits.MarkSnapshotExposed(stream), name, WithNativeInputBudget(name, options), token);
        OpenPathForContentDetection = openPathForContentDetection;

        Stream PrepareReadStream(Stream stream) => acceptsOwnedSnapshot
            ? stream : ReaderInputLimits.MarkSnapshotExposed(stream);
    }

    public string Id { get; }
    public string DisplayName { get; }
    public string? Description { get; }
    public ReaderHandlerOrigin Origin { get; }
    public ReaderInputKind Kind { get; }
    public bool UseDetectedKindFallback { get; }
    public IReadOnlyList<string> Extensions { get; }
    public long? DefaultMaxInputBytes { get; }
    public IReadOnlyDictionary<string, long> DefaultMaxInputBytesByExtension { get; }
    public long? MaxInputBytesCeiling { get; }
    private long? SafeIngestionMaxInputBytes { get; }
    public int InputLimitProbeBytes { get; }
    public Func<ReadOnlyMemory<byte>, long?>? ResolveMaxInputBytesFromPrefix { get; }
    public ReaderSourceHashBehavior SourceHashBehavior { get; }
    public ReaderWarningBehavior WarningBehavior { get; }
    public bool DeterministicOutput { get; }
    public Func<string, ReaderOptions, CancellationToken, IEnumerable<ReaderChunk>>? ReadPath { get; }
    public Func<Stream, string?, ReaderOptions, CancellationToken, IEnumerable<ReaderChunk>>? ReadStream { get; }
    public Func<string, ReaderOptions, CancellationToken, OfficeDocumentReadResult>? ReadDocumentPath { get; }
    public Func<string, ReaderOptions, CancellationToken, OfficeDocumentReadResult>? ReadDirectoryBundle { get; }
    public Func<Stream, string?, ReaderOptions, CancellationToken, OfficeDocumentReadResult>? ReadDocumentStream { get; }
    public Func<string, ReaderOptions, CancellationToken, Task<OfficeDocumentReadResult>>? ReadDocumentPathAsync { get; }
    public Func<Stream, string?, ReaderOptions, CancellationToken, Task<OfficeDocumentReadResult>>? ReadDocumentStreamAsync { get; }
    public Func<Stream, string?, ReaderOptions, CancellationToken, bool>? ProbeStream { get; }
    public Func<Stream, string?, ReaderOptions, CancellationToken, bool>? ExtensionValidationProbeStream { get; }
    internal Func<string, FileStream>? OpenPathForContentDetection { get; }
    public bool SupportsPathInput => ReadPath != null || ReadDocumentPath != null || ReadDocumentPathAsync != null;
    public bool SupportsStreamInput => ReadStream != null || ReadDocumentStream != null || ReadDocumentStreamAsync != null;

    public static ReaderHandlerDescriptor Create(ReaderHandlerRegistration registration) {
        ArgumentNullException.ThrowIfNull(registration);

        string id = (registration.Id ?? string.Empty).Trim();
        if (id.Length == 0) throw new ArgumentException("Handler Id cannot be empty.", nameof(registration));
        if (registration.ReadPath == null &&
            registration.ReadStream == null &&
            registration.ReadDocumentPath == null &&
            registration.ReadDirectoryBundle == null &&
            registration.ReadDocumentStream == null &&
            registration.ReadDocumentPathAsync == null &&
            registration.ReadDocumentStreamAsync == null) {
            throw new ArgumentException(
                "Handler must define a synchronous or asynchronous reader for paths and/or streams.",
                nameof(registration));
        }

        if (registration.DefaultMaxInputBytes.HasValue && registration.DefaultMaxInputBytes.Value < 1) {
            throw new ArgumentException("DefaultMaxInputBytes must be greater than 0 when specified.", nameof(registration));
        }
        if (registration.SupportsIncrementalPath && registration.ReadPath == null ||
            registration.SupportsIncrementalStream && registration.ReadStream == null) {
            throw new ArgumentException("Incremental support requires the corresponding chunk delegate.", nameof(registration));
        }

        IReadOnlyList<string> extensions = NormalizeExtensions(registration.Extensions);
        IReadOnlyList<string> projectionExtensions = NormalizeExtensions(registration.TextAndMetadataExtensions);
        if (projectionExtensions.Count > 0 && (!registration.SupportsTextAndMetadata ||
            projectionExtensions.Any(extension => !extensions.Contains(extension, StringComparer.OrdinalIgnoreCase))))
            throw new ArgumentException("TextAndMetadata extensions must belong to a supporting handler's registered extensions.", nameof(registration));
        if (extensions.Count == 0 && !registration.UseDetectedKindFallback) {
            throw new ArgumentException("Handler must define at least one extension unless it is a detected-kind fallback.", nameof(registration));
        }
        IReadOnlyDictionary<string, long> defaultMaxInputBytesByExtension = NormalizeExtensionLimits(
            registration.DefaultMaxInputBytesByExtension, extensions);
        if (registration.MaxInputBytesCeiling.HasValue && registration.MaxInputBytesCeiling.Value < 1) {
            throw new ArgumentException("MaxInputBytesCeiling must be greater than zero when configured.", nameof(registration));
        }
        if ((registration.InputLimitProbeBytes == 0) != (registration.ResolveMaxInputBytesFromPrefix == null)) {
            throw new ArgumentException("InputLimitProbeBytes and ResolveMaxInputBytesFromPrefix must be configured together.", nameof(registration));
        }
        if (registration.InputLimitProbeBytes < 0 || registration.InputLimitProbeBytes > MaximumInputLimitProbeBytes) {
            throw new ArgumentException($"InputLimitProbeBytes must be between 1 and {MaximumInputLimitProbeBytes} when configured.", nameof(registration));
        }

        return new ReaderHandlerDescriptor(
            id,
            string.IsNullOrWhiteSpace(registration.DisplayName) ? id : registration.DisplayName!.Trim(),
            registration.Description,
            registration.Origin,
            registration.Kind,
            registration.UseDetectedKindFallback,
            extensions,
            registration.DefaultMaxInputBytes,
            defaultMaxInputBytesByExtension,
            registration.MaxInputBytesCeiling,
            registration.SafeIngestionMaxInputBytes,
            registration.InputLimitProbeBytes,
            registration.ResolveMaxInputBytesFromPrefix,
            registration.SourceHashBehavior,
            registration.WarningBehavior,
            registration.DeterministicOutput,
            registration.AcceptsOwnedSnapshot,
            registration.ReadPath,
            registration.ReadStream,
            registration.ReadDocumentPath,
            registration.ReadDirectoryBundle,
            registration.ReadDocumentStream,
            registration.ReadDocumentPathAsync,
            registration.ReadDocumentStreamAsync,
            registration.ProbeStream,
            registration.ExtensionValidationProbeStream,
            registration.OpenPathForContentDetection) {
                FormatQualifications = NormalizeQualifications(registration.FormatQualifications, extensions, id),
                SupportsTextAndMetadata = registration.SupportsTextAndMetadata,
                TextAndMetadataExtensions = Array.AsReadOnly(projectionExtensions.ToArray()),
                SupportsIncrementalPath = registration.SupportsIncrementalPath,
                SupportsIncrementalStream = registration.SupportsIncrementalStream,
                ClassifyReadError = registration.ClassifyReadError
            };
    }

    private static IReadOnlyList<ReaderFormatQualification> NormalizeQualifications(
        IReadOnlyList<ReaderFormatQualification>? profiles, IReadOnlyList<string> extensions, string handlerId) {
        var byExtension = new Dictionary<string, ReaderFormatQualification>(StringComparer.OrdinalIgnoreCase);
        foreach (var profile in profiles ?? Array.Empty<ReaderFormatQualification>()) {
            if (profile == null || !extensions.Contains(profile.Extension, StringComparer.OrdinalIgnoreCase) || byExtension.ContainsKey(profile.Extension))
                throw new ArgumentException("Format profiles must identify distinct registered extensions.", nameof(profiles));
            byExtension.Add(profile.Extension, profile);
        }
        return Array.AsReadOnly(extensions.Select(extension => byExtension.TryGetValue(extension, out var profile)
            ? profile : new ReaderFormatQualification(extension, handlerId + extension)).ToArray());
    }

    public ReaderHandlerCapability ToCapability() {
        return new ReaderHandlerCapability {
            Id = Id,
            SupportsTextAndMetadata = SupportsTextAndMetadata,
            TextAndMetadataExtensions = Array.AsReadOnly(TextAndMetadataExtensions.ToArray()),
            FormatQualifications = Array.AsReadOnly(FormatQualifications.ToArray()),
            DisplayName = DisplayName,
            Description = Description,
            Origin = Origin,
            Kind = Kind,
            SupportsIncrementalPath = SupportsIncrementalPath,
            SupportsIncrementalStream = SupportsIncrementalStream,
            Extensions = Extensions.ToArray(),
            SupportsPath = SupportsPathInput,
            SupportsStream = SupportsStreamInput,
            SupportsDocumentPath = ReadDocumentPath != null || ReadDocumentPathAsync != null,
            SupportsDirectoryBundle = ReadDirectoryBundle != null,
            SupportsDocumentStream = ReadDocumentStream != null || ReadDocumentStreamAsync != null,
            SupportsAsyncPath = ReadDocumentPathAsync != null,
            SupportsAsyncStream = ReadDocumentStreamAsync != null,
            SchemaId = ReaderCapabilitySchema.Id,
            SchemaVersion = ReaderCapabilitySchema.Version,
            DefaultMaxInputBytes = DefaultMaxInputBytes,
            DefaultMaxInputBytesByExtension = DefaultMaxInputBytesByExtension.ToDictionary(
                static entry => entry.Key, static entry => entry.Value, StringComparer.OrdinalIgnoreCase),
            WarningBehavior = WarningBehavior,
            DeterministicOutput = DeterministicOutput
        };
    }

    public long? ResolveDefaultMaxInputBytes(string? sourceName) {
        // Use the same extension as handler selection, including the routed extension of a conventional file name.
        string extension = DocumentReaderEngine.GetRoutingExtension(sourceName);
        return extension.Length > 0 && DefaultMaxInputBytesByExtension.TryGetValue(extension, out long value)
            ? value
            : DefaultMaxInputBytes;
    }

    public long? ResolveInputCeiling(ReaderOptions options) =>
        options.StrictFormatLimits && SafeIngestionMaxInputBytes is long safe
            ? Math.Min(safe, MaxInputBytesCeiling ?? safe) : MaxInputBytesCeiling;

    private ReaderOptions WithNativeInputBudget(string? sourceName, ReaderOptions options) {
        if (!options.InputByteBudget.HasValue) return options;
        long maximum = options.InputByteBudget.Value;
        long? configured = options.MaxInputBytes ?? ResolveDefaultMaxInputBytes(sourceName);
        if (configured.HasValue) maximum = Math.Min(maximum, configured.Value);
        if (ResolveInputCeiling(options) is long ceiling) maximum = Math.Min(maximum, ceiling);
        ReaderOptions bounded = DocumentReaderEngine.NormalizeOptions(options);
        bounded.MaxInputBytes = maximum;
        return bounded;
    }

    private static IReadOnlyDictionary<string, long> NormalizeExtensionLimits(
        IReadOnlyDictionary<string, long>? limits,
        IReadOnlyList<string> extensions) {
        var normalized = new Dictionary<string, long>(StringComparer.OrdinalIgnoreCase);
        if (limits == null) return normalized;
        var claimed = new HashSet<string>(extensions, StringComparer.OrdinalIgnoreCase);
        foreach (KeyValuePair<string, long> entry in limits) {
            string extension = DocumentReaderEngine.NormalizeExtension(entry.Key);
            if (extension.Length == 0 || !claimed.Contains(extension)) {
                throw new ArgumentException($"Per-extension input limit '{entry.Key}' is not claimed by the handler.", nameof(limits));
            }
            if (entry.Value < 1) throw new ArgumentException("Per-extension input limits must be greater than 0.", nameof(limits));
            normalized[extension] = entry.Value;
        }
        return normalized;
    }

    private static IReadOnlyList<string> NormalizeExtensions(IReadOnlyList<string>? extensions) {
        var normalized = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        if (extensions != null) {
            foreach (string extension in extensions) {
                string value = DocumentReaderEngine.NormalizeExtension(extension);
                if (value.Length > 0) {
                    normalized.Add(value);
                }
            }
        }

        return normalized.OrderBy(static extension => extension, StringComparer.Ordinal).ToArray();
    }
}
