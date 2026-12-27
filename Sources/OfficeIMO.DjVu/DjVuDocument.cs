using System.Security.Cryptography;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.DjVu;

/// <summary>An owned, immutable snapshot of a DjVu document and its explicitly resolved components.</summary>
public sealed class DjVuDocument : IDisposable {
    /// <summary>Completes the document lifetime. The in-memory model holds no open input stream.</summary>
    public void Dispose() { }

    internal readonly DjVuLoadOptions ReadOptions;
    internal readonly Dictionary<string, DjVuComponent> Components;
    private readonly Dictionary<string, IReadOnlyList<DjVuChunk>> _textChunks = new Dictionary<string, IReadOnlyList<DjVuChunk>>(StringComparer.Ordinal);
    private DjVuDocument(byte[] source, DjVuLoadOptions options, CancellationToken cancellation) {
        ReadOptions = options;
        SourceLengthBytes = source.LongLength;
        var budget = new DjVuReadBudget(options, cancellation);
        var container = new DjVuContainerReader(budget);
        var components = container.Read(source);
        Components = components.ToDictionary(c => c.Id, StringComparer.Ordinal);
        ValidateIncludes(budget);
        var pages = new List<DjVuPage>();
        foreach (var component in components) {
            if (component.Kind != 1) continue;
            pages.Add(new DjVuPage(this, component, pages.Count + 1, budget));
        }
        Pages = pages.AsReadOnly();
        Bookmarks = DjVuBookmarkReader.Read(container.Root, this, budget, out string? navigationDiagnostic);
        BookmarkDiagnostic = navigationDiagnostic;
        using var algorithm = SHA256.Create();
        SourceSha256 = BitConverter.ToString(algorithm.ComputeHash(source)).Replace("-", string.Empty).ToLowerInvariant();
    }

    /// <summary>Pages in the source directory's order.</summary>
    public IReadOnlyList<DjVuPage> Pages { get; }
    /// <summary>Stored document outline entries in source order.</summary>
    public IReadOnlyList<DjVuBookmark> Bookmarks { get; }
    /// <summary>A malformed outline diagnostic; null for absent or valid outlines.</summary>
    public string? BookmarkDiagnostic { get; }
    /// <summary>SHA-256 of the exact primary input snapshot. Resolved indirect components are separate inputs.</summary>
    public string SourceSha256 { get; }
    /// <summary>Length of the exact primary input snapshot, excluding explicitly resolved components.</summary>
    public long SourceLengthBytes { get; }

    /// <summary>Loads and copies a DjVu file from memory, applying aggregate document limits; a byte array converts implicitly.</summary>
    public static DjVuDocument Load(ReadOnlyMemory<byte> bytes, DjVuLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadDocument(OfficeLimitOwners.DjVu, options?.OnReport, () => {
        var snapshot = (options ?? new DjVuLoadOptions()).Snapshot();
        cancellationToken.ThrowIfCancellationRequested();
        CheckSource(bytes.Length, snapshot);
        return new DjVuDocument(bytes.ToArray(), snapshot, cancellationToken);
    }, LoadDiagnostics);

    /// <summary>Loads from the current position of a readable stream, including non-seekable streams. Leaves the stream open.</summary>
    public static DjVuDocument Load(Stream stream, DjVuLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadDocument(OfficeLimitOwners.DjVu, options?.OnReport, () => {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanRead) throw new ArgumentException("DjVu input stream must be readable.", nameof(stream));
        return LoadSnapshot(stream, options, cancellationToken, useFileLength: false);
    }, LoadDiagnostics);

    /// <summary>Loads a file and closes its handle before returning. Component IDs never trigger implicit file access.</summary>
    public static DjVuDocument Load(string path, DjVuLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadDocument(OfficeLimitOwners.DjVu, options?.OnReport, () => {
        ArgumentNullException.ThrowIfNull(path);
        using var stream = File.OpenRead(path);
        return LoadSnapshot(stream, options, cancellationToken, useFileLength: true);
    }, LoadDiagnostics);

    /// <summary>Asynchronously reads a file and closes it before returning the document.</summary>
    public static async Task<DjVuDocument> LoadAsync(string path, DjVuLoadOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        cancellationToken.ThrowIfCancellationRequested();
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read, 81920, useAsync: true);
        return await LoadAsync(stream, options, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously reads from the current position and leaves the caller's stream open.</summary>
    public static Task<DjVuDocument> LoadAsync(Stream stream, DjVuLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.LoadDocumentAsync(OfficeLimitOwners.DjVu, options?.OnReport, async () => {
            var snapshot = (options ?? new DjVuLoadOptions()).Snapshot();
            byte[] source;
            try {
                source = await OfficeStreamReader.ReadForwardBytesAsync(stream, cancellationToken, snapshot.MaxInputBytes).ConfigureAwait(false);
            } catch (InvalidDataException exception) when (OfficeStreamReader.IsSizeLimitException(exception)) {
                throw DjVuLimit.Exceeded(nameof(DjVuLoadOptions.MaxInputBytes), snapshot.MaxInputBytes);
            }
            return new DjVuDocument(source, snapshot, cancellationToken);
        }, LoadDiagnostics);

    private static IEnumerable<OfficeDiagnostic> LoadDiagnostics(DjVuDocument document) =>
        document.BookmarkDiagnostic is { } message
            ? new[] { new OfficeDiagnostic("Bookmarks", OfficeDiagnosticSeverity.Warning, message) }
            : Array.Empty<OfficeDiagnostic>();

    private static DjVuDocument LoadSnapshot(Stream stream, DjVuLoadOptions? options, CancellationToken cancellationToken,
        bool useFileLength) {
        var snapshot = (options ?? new DjVuLoadOptions()).Snapshot();
        cancellationToken.ThrowIfCancellationRequested();
        byte[] source;
        try {
            source = useFileLength
                ? OfficeStreamReader.ReadRemainingBytes(stream, cancellationToken, snapshot.MaxInputBytes)
                : OfficeStreamReader.ReadForwardBytes(stream, cancellationToken, snapshot.MaxInputBytes);
        } catch (InvalidDataException exception) when (OfficeStreamReader.IsSizeLimitException(exception)) {
            throw DjVuLimit.Exceeded(nameof(DjVuLoadOptions.MaxInputBytes), snapshot.MaxInputBytes);
        }
        return new DjVuDocument(source, snapshot, cancellationToken);
    }

    private static void CheckSource(long length, DjVuLoadOptions options) {
        if (length > options.MaxInputBytes) throw DjVuLimit.Exceeded(nameof(DjVuLoadOptions.MaxInputBytes), options.MaxInputBytes, length);
    }

    internal IEnumerable<DjVuChunk> PageChunks(DjVuComponent component, CancellationToken cancellation) {
        int visits = 0;
        var includedComponents = new HashSet<string>(StringComparer.Ordinal);
        return Enumerate(component, 1);
        IEnumerable<DjVuChunk> Enumerate(DjVuComponent current, int depth) {
            cancellation.ThrowIfCancellationRequested();
            if (depth > ReadOptions.MaxDepth) throw DjVuLimit.Exceeded(nameof(DjVuLoadOptions.MaxDepth), ReadOptions.MaxDepth, depth);
            if (!includedComponents.Add(current.Id)) yield break;
            foreach (var chunk in current.Form.Children) {
                cancellation.ThrowIfCancellationRequested();
                if (++visits > ReadOptions.MaxChunks) throw DjVuLimit.Exceeded(nameof(DjVuLoadOptions.MaxChunks), ReadOptions.MaxChunks, visits);
                if (chunk.Id == "INCL") {
                    string id = DjVuBinary.Utf8.GetString(chunk.Source, chunk.Offset, chunk.Length);
                    foreach (var included in Enumerate(Components[id], depth + 1)) yield return included;
                } else yield return chunk;
            }
        }
    }

    private void ValidateIncludes(DjVuReadBudget budget) {
        var state = new Dictionary<string, int>(StringComparer.Ordinal);
        var heights = new Dictionary<string, int>(StringComparer.Ordinal);
        foreach (var component in Components.Values) Visit(component, 1);
        int Visit(DjVuComponent component, int depth) {
            budget.Cancellation.ThrowIfCancellationRequested();
            if (depth > ReadOptions.MaxDepth) throw DjVuLimit.Exceeded(nameof(DjVuLoadOptions.MaxDepth), ReadOptions.MaxDepth, depth);
            if (state.TryGetValue(component.Id, out int current)) {
                if (current == 1) throw new InvalidDataException("Cyclic DjVu component inclusion.");
                return heights[component.Id];
            }
            state[component.Id] = 1;
            int height = 1;
            foreach (var chunk in component.Form.Children.Where(c => c.Id == "INCL")) {
                budget.Cancellation.ThrowIfCancellationRequested();
                string id = DjVuBinary.Utf8.GetString(chunk.Source, chunk.Offset, chunk.Length);
                if (!Components.TryGetValue(id, out var included) || included.Kind is not (0 or 3)) throw new InvalidDataException("DjVu INCL does not identify a shared component.");
                height = Math.Max(height, Visit(included, depth + 1) + 1);
                if (height > ReadOptions.MaxDepth) throw DjVuLimit.Exceeded(nameof(DjVuLoadOptions.MaxDepth), ReadOptions.MaxDepth, height);
            }
            state[component.Id] = 2;
            return heights[component.Id] = height;
        }
    }

    // Inspect shared components once during construction. Two distinct layers
    // suffice to diagnose ambiguous text without retaining flattened chunk lists.
    internal IReadOnlyList<DjVuChunk> TextChunks(DjVuComponent component, DjVuReadBudget budget) {
        budget.Cancellation.ThrowIfCancellationRequested();
        if (_textChunks.TryGetValue(component.Id, out var cached)) return cached;
        var result = new List<DjVuChunk>(2);
        foreach (var chunk in component.Form.Children) {
            budget.Cancellation.ThrowIfCancellationRequested();
            if (chunk.Id == "TXTa" || chunk.Id == "TXTz") Add(chunk);
            else if (chunk.Id == "INCL") {
                string id = DjVuBinary.Utf8.GetString(chunk.Source, chunk.Offset, chunk.Length);
                foreach (var text in TextChunks(Components[id], budget)) Add(text);
            }
            if (result.Count == 2) break;
        }
        var value = result.AsReadOnly();
        _textChunks.Add(component.Id, value);
        return value;

        void Add(DjVuChunk chunk) {
            if (result.Count < 2 && !result.Contains(chunk)) result.Add(chunk);
        }
    }
}
