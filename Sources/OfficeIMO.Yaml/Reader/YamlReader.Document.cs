namespace OfficeIMO.Yaml;

public sealed partial class YamlReader {
    // Public readers can outlive Dispose. Only a reader no caller sees can be reused.
    [ThreadStatic] private static YamlReader? t_documentReader;

    /// <summary>
    /// Takes this thread's returned reader, or creates one, over a whole text. Dispose it after reading and then pass it
    /// to <see cref="Return"/>.
    /// </summary>
    internal static YamlReader Rent(string text, YamlReaderOptions settings, CancellationToken cancellationToken) {
        YamlReader? reader = t_documentReader;
        if (reader is null || (settings.MaxInputBytes is long max && text.Length > max)) return new YamlReader(text.AsMemory(), settings, cancellationToken);
        t_documentReader = null;
        reader._disposed = false;
        reader._memory = text.AsMemory();
        reader._string = text;
        reader._options = settings;
        reader._c.Initialize(settings, cancellationToken);
        return reader;
    }

    /// <summary>
    /// Keeps a rented reader for this thread's next text, if it read its text to the end and has a small parser stack.
    /// It holds no input, tags or findings meanwhile, even if no next text ever comes.
    /// </summary>
    internal static void Return(YamlReader reader) {
        if (!reader._finished || reader._states.Length > 64 || t_documentReader is not null) return;
        reader.ResetDocument();
        t_documentReader = reader;
    }

    internal static void ReadDocument(YamlDocument document, YamlLoadOptions options, YamlNodeTable table,
        IReadOnlyList<YamlSchema>? partSchemas, CancellationToken cancellationToken) {
        YamlReader reader = Rent(document._source, options.ReaderOptions, cancellationToken);
        using (reader) {
            new YamlTreeBuilder(document, options, table, partSchemas).Run(reader);
        }
        Return(reader);
    }

    private void ResetDocument() {
        _c.ResetDocument();
        _memory = default;
        _string = _stringValue = null;
        _options = YamlReaderOptions.Default;
        _event = default;
        _pending = null;
        _hasPending = _finished = _faulted = false;
        _diagnostics = null;
        _state = YamlParserState.StreamStart;
        _stateCount = _depth = _lastEnd = _lastEndLine = _lastEndColumn = 0;
        _nextFrom = _keyStart = -1;
        _implicitDocumentAllowed = true;
        _documentSchema = YamlSchema.Core;
        _versionMajor = _versionMinor = -1;
        _tagDirectives = Array.Empty<YamlTagDirective>();
        _tagDirectivesInherited = false;
        _tagDirectiveCount = _tagCacheNext = 0;
        _tagCachePrefix = _tagCacheSuffix = _tagCacheValue = null;
    }
}
