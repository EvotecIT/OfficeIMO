namespace OfficeIMO.Pdf;

/// <summary>
/// Reuses immutable font decoding state for pages and forms that reference the same resource dictionary.
/// The cache is owned by one parsed document, so entries cannot cross document object graphs.
/// </summary>
internal sealed class PdfFontResourceCache {
    private const int MaxFontResources = 64;
    private const long MaxEstimatedRetainedFontBytes = 64L * 1024 * 1024;
    private static readonly PdfFontResourceSet Empty = new(
        new Dictionary<string, PdfFontResource>(StringComparer.Ordinal),
        new Dictionary<string, Func<byte[], int, string>>(StringComparer.Ordinal),
        new Dictionary<string, Func<byte[], double>>(StringComparer.Ordinal));

    // Most recently used entries sit at the front. Documents with more fonts than the cache holds
    // evict the least recently used font instead of rebuilding every later font on each page or form.
    private Dictionary<PdfDictionary, LinkedListNode<CachedFont>>? _fonts;
    private readonly LinkedList<CachedFont> _recency = new();
    private readonly object _sync = new();
    private long _estimatedRetainedFontBytes;

    internal PdfFontResourceSet GetOrCreate(
        PdfDictionary? resources,
        Dictionary<int, PdfIndirectObject> objects, bool forDrawing = false,
        System.Threading.CancellationToken cancellationToken = default) {
        if (resources is null) {
            return Empty;
        }

        return ResourceResolver.CreateFontResourceSet(resources, objects,
            (name, font, graph) => ResolveFont(name, font, graph, forDrawing, cancellationToken));
    }

    /// <summary>Resolves local aliases without constructing unused text decoders or width providers.</summary>
    internal Dictionary<string, PdfFontResource> GetFonts(
        PdfDictionary? resources, Dictionary<int, PdfIndirectObject> objects, bool forDrawing = false,
        System.Threading.CancellationToken cancellationToken = default) =>
        ResourceResolver.GetFontsForResources(resources, objects,
            (name, font, graph) => ResolveFont(name, font, graph, forDrawing, cancellationToken));

    private PdfFontResource ResolveFont(string name, PdfDictionary font, Dictionary<int, PdfIndirectObject> graph,
        bool forDrawing, System.Threading.CancellationToken cancellationToken) {
        PdfFontResource resource;
        lock (_sync) resource = GetOrCreateFont(name, font, graph);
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

        var entry = new CachedFont(font, created, estimatedBytes);
        LinkedListNode<CachedFont> node = _recency.AddFirst(entry);
        fonts.Add(font, node);
        _estimatedRetainedFontBytes += estimatedBytes;
        created.ObserveDrawingResolution(resolved => {
            lock (_sync) {
                if (!fonts.TryGetValue(font, out LinkedListNode<CachedFont>? current) || !ReferenceEquals(current, node)) return;
                long projected = EstimateRetainedBytes(resolved);
                long withoutCurrent = _estimatedRetainedFontBytes - entry.EstimatedBytes;
                if (projected > MaxEstimatedRetainedFontBytes - withoutCurrent) {
                    Evict(fonts, node);
                } else {
                    _estimatedRetainedFontBytes = withoutCurrent + projected;
                    entry.EstimatedBytes = projected;
                }
            }
        });
        return created;
    }

    private void Evict(Dictionary<PdfDictionary, LinkedListNode<CachedFont>> fonts, LinkedListNode<CachedFont> node) {
        _recency.Remove(node);
        fonts.Remove(node.Value.Font);
        _estimatedRetainedFontBytes -= node.Value.EstimatedBytes;
    }

    private sealed class CachedFont {
        internal CachedFont(PdfDictionary font, PdfFontResource resource, long estimatedBytes) {
            Font = font;
            Resource = resource;
            EstimatedBytes = estimatedBytes;
        }

        internal PdfDictionary Font { get; }
        internal PdfFontResource Resource { get; }
        internal long EstimatedBytes { get; set; }
    }

    // Reads only what the font already holds: estimating never decodes a program or builds a drawing program that resolves on read.
    private static long EstimateRetainedBytes(PdfFontResource font) {
        if (font.RetainedDrawingResource is PdfFontResource resolved) return EstimateRetainedBytes(resolved);
        long embeddedBytes = font.DecodedEmbeddedTrueTypeFont?.LongLength ?? font.PendingEmbeddedProgramBytes;
        long drawingBytes = 0;
        if (font.RawDrawingProgram is PdfDrawingFontProgram drawing) {
            // The rebuilt program normally is EmbeddedTrueTypeFont. Its glyph delegates also
            // retain the original sfnt bytes, and CID and Unicode maps have their own storage.
            drawingBytes = drawing.OriginalProgramByteCount + (drawing.CidToGlyphMap?.LongLength ?? 0) +
                drawing.UnicodeGlyphs.Count * 64L;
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
            !ReferenceEquals(fallbackProgram, font.DecodedEmbeddedTrueTypeFont)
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
