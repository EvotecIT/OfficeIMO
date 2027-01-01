namespace OfficeIMO.Pdf;

/// <summary>
/// Reuses immutable font decoding state for pages and forms that reference the same resource dictionary.
/// The cache is owned by one parsed document, so entries cannot cross document object graphs.
/// </summary>
internal sealed class PdfFontResourceCache {
    private const int MaxFontResources = 512;
    private const long MaxEstimatedRetainedFontBytes = 64L * 1024 * 1024;

    /// <summary>A set without fonts. Reading content adds the fonts of its graphics states to the set, so every reader gets its own.</summary>
    internal static PdfFontResourceSet CreateEmpty() => new(
        new Dictionary<string, PdfFontResource>(StringComparer.Ordinal),
        new Dictionary<string, Func<byte[], int, string>>(StringComparer.Ordinal),
        new Dictionary<string, Func<byte[], double>>(StringComparer.Ordinal));

    // Most recently used entries sit at the front. Documents with more fonts than the cache holds
    // evict the least recently used font instead of rebuilding every later font on each page or form.
    private Dictionary<PdfDictionary, LinkedListNode<CachedFont>>? _fonts;
    private readonly LinkedList<CachedFont> _recency = new();
    private readonly object _sync = new();
    private long _estimatedRetainedFontBytes;

    /// <summary>
    /// Resolves the fonts of a resource dictionary with their decoders and width providers. With
    /// <paramref name="staysInDocument"/>, no font outlives this read of the document, so embedded programs are left
    /// in the document's bytes.
    /// </summary>
    internal PdfFontResourceSet GetOrCreate(
        PdfDictionary? resources,
        Dictionary<int, PdfIndirectObject> objects, bool forDrawing = false,
        bool staysInDocument = false, System.Threading.CancellationToken cancellationToken = default) {
        if (resources is null) {
            return CreateEmpty();
        }

        return ResourceResolver.CreateFontResourceSet(resources, objects,
            (name, font, graph) => ResolveFont(name, font, graph, forDrawing, staysInDocument, cancellationToken));
    }

    /// <summary>Resolves local aliases without constructing unused text decoders or width providers.</summary>
    internal Dictionary<string, PdfFontResource> GetFonts(
        PdfDictionary? resources, Dictionary<int, PdfIndirectObject> objects, bool forDrawing = false,
        System.Threading.CancellationToken cancellationToken = default) =>
        ResourceResolver.GetFontsForResources(resources, objects,
            (name, font, graph) => ResolveFont(name, font, graph, forDrawing, staysInDocument: false, cancellationToken));

    private PdfFontResource ResolveFont(string name, PdfDictionary font, Dictionary<int, PdfIndirectObject> graph,
        bool forDrawing, bool staysInDocument, System.Threading.CancellationToken cancellationToken) {
        PdfFontResource resource;
        lock (_sync) resource = GetOrCreateFont(name, font, graph);
        if (!staysInDocument) resource.DetachEmbeddedProgram();
        // Conversion can call back into retention accounting. Never hold the cache lock while
        // taking the shared program lock, including when another alias resolves concurrently.
        return forDrawing ? resource.ForDrawing(cancellationToken) : resource;
    }

    private PdfFontResource GetOrCreateFont(
        string resourceName,
        PdfDictionary font,
        Dictionary<int, PdfIndirectObject> objects) {
        Dictionary<PdfDictionary, LinkedListNode<CachedFont>> fonts =
            _fonts ??= new Dictionary<PdfDictionary, LinkedListNode<CachedFont>>();
        if (fonts.TryGetValue(font, out LinkedListNode<CachedFont>? existing)) {
            if (!ReferenceEquals(_recency.First, existing)) {
                _recency.Remove(existing);
                _recency.AddFirst(existing);
            }
            return existing.Value.Resource.WithResourceName(resourceName);
        }

        PdfFontResource created = ResourceResolver.CreateFontResource(resourceName, font, objects);
        long estimatedBytes = EstimateRetainedBytes(created);
        if (estimatedBytes > MaxEstimatedRetainedFontBytes) return created;
        while (_recency.Last is LinkedListNode<CachedFont> oldest &&
               (fonts.Count >= MaxFontResources ||
                estimatedBytes > MaxEstimatedRetainedFontBytes - _estimatedRetainedFontBytes)) {
            Evict(fonts, oldest);
        }

        var entry = new CachedFont(this, font, created, estimatedBytes);
        LinkedListNode<CachedFont> node = _recency.AddFirst(entry);
        fonts.Add(font, node);
        _estimatedRetainedFontBytes += estimatedBytes;
        // A font kept by a text span outlives the document, so these observers hold the cache's entry weakly.
        var current = new WeakReference<LinkedListNode<CachedFont>>(node);
        created.ObserveDrawingResolution(resolved => Recharge(current, resolved));
        created.ObserveEmbeddedProgramDecoded(() => Recharge(current, created));
        return created;
    }

    // Charges the entry what it retains now: a drawing program once drawing resolves, or the decoded program once
    // text extraction or drawing decodes it. An entry that no longer fits the budget is evicted.
    private static void Recharge(WeakReference<LinkedListNode<CachedFont>> current, PdfFontResource retained) {
        if (!current.TryGetTarget(out LinkedListNode<CachedFont>? node)) return;
        PdfFontResourceCache cache = node.Value.Owner;
        lock (cache._sync) {
            Dictionary<PdfDictionary, LinkedListNode<CachedFont>>? fonts = cache._fonts;
            if (fonts == null || !fonts.TryGetValue(node.Value.Font, out LinkedListNode<CachedFont>? cached) ||
                !ReferenceEquals(cached, node)) return;
            CachedFont entry = node.Value;
            long projected = EstimateRetainedBytes(retained);
            long withoutCurrent = cache._estimatedRetainedFontBytes - entry.EstimatedBytes;
            if (projected > MaxEstimatedRetainedFontBytes - withoutCurrent) {
                cache.Evict(fonts, node);
            } else {
                cache._estimatedRetainedFontBytes = withoutCurrent + projected;
                entry.EstimatedBytes = projected;
            }
        }
    }

    private void Evict(Dictionary<PdfDictionary, LinkedListNode<CachedFont>> fonts, LinkedListNode<CachedFont> node) {
        _recency.Remove(node);
        fonts.Remove(node.Value.Font);
        _estimatedRetainedFontBytes -= node.Value.EstimatedBytes;
    }

    private sealed class CachedFont {
        internal CachedFont(PdfFontResourceCache owner, PdfDictionary font, PdfFontResource resource, long estimatedBytes) {
            Owner = owner;
            Font = font;
            Resource = resource;
            EstimatedBytes = estimatedBytes;
        }

        internal PdfFontResourceCache Owner { get; }
        internal PdfDictionary Font { get; }
        internal PdfFontResource Resource { get; }
        internal long EstimatedBytes { get; set; }
    }

    // Reads only what the font already holds: estimating never decodes a program or builds a drawing program that resolves on read.
    private static long EstimateRetainedBytes(PdfFontResource font) {
        if (font.RetainedDrawingResource is PdfFontResource resolved) return EstimateRetainedBytes(resolved);
        // A decoded CIDFontType2 program that does not load on its own is still kept for composite text.
        byte[]? decodedProgram = font.DecodedEmbeddedTrueTypeFont ?? font.DecodedEmbeddedProgram;
        long embeddedBytes = decodedProgram?.LongLength ?? font.PendingEmbeddedProgramBytes;
        long drawingBytes = 0;
        if (font.RawDrawingProgram is PdfDrawingFontProgram drawing) {
            // The rebuilt program normally is EmbeddedTrueTypeFont. Its glyph delegates also
            // retain the original sfnt bytes, and CID and Unicode maps have their own storage.
            drawingBytes = drawing.OriginalProgramByteCount + (drawing.CidToGlyphMap?.LongLength ?? 0) +
                drawing.UnicodeGlyphs.Count * 16L;
            if (!ReferenceEquals(drawing.Program, font.DecodedEmbeddedTrueTypeFont)) drawingBytes += drawing.Program.LongLength;
        }
        long cmapBytes = font.CMap?.EstimatedRetainedBytes ?? 0;
        long differencesBytes = (font.Differences?.Count ?? 0) * 96L;
        if (font.Differences != null) {
            foreach (string destination in font.Differences.Values) differencesBytes += destination.Length * (long)sizeof(char);
        }
        long type3Bytes = font.Type3?.EstimatedRetainedBytes ?? 0;
        // A composite text fallback holds its own copy of a program that did not load as the embedded font.
        long fallbackBytes = font.KnownCidTextFallback?.PendingProgramBytes is byte[] fallbackProgram &&
            !ReferenceEquals(fallbackProgram, decodedProgram)
                ? fallbackProgram.LongLength
                : 0;
        return embeddedBytes + drawingBytes + cmapBytes + differencesBytes + type3Bytes + fallbackBytes + 1024L;
    }
}

internal sealed class PdfFontResourceSet {
    internal PdfFontResourceSet(
        Dictionary<string, PdfFontResource> fonts,
        Dictionary<string, Func<byte[], int, string>> decoders,
        Dictionary<string, Func<byte[], double>> widthProviders) {
        Fonts = fonts;
        Decoders = decoders;
        WidthProviders = widthProviders;
    }

    internal Dictionary<string, PdfFontResource> Fonts { get; }
    internal Dictionary<string, Func<byte[], int, string>> Decoders { get; }
    internal Dictionary<string, Func<byte[], double>> WidthProviders { get; }
}
