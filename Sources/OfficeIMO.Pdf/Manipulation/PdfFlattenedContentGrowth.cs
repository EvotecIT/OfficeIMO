namespace OfficeIMO.Pdf;

/// <summary>Tracks generated flattening work and validates reused appearance streams.</summary>
internal sealed class PdfFlattenedContentGrowth {
    private readonly Dictionary<int, PdfIndirectObject> _objects;
    private readonly PdfReadLimits _limits;
    private readonly int? _firstGeneratedObject;
    private readonly CancellationToken _cancellationToken;
    private readonly Dictionary<PdfStream, byte[]> _decoded = new();
    private readonly PdfDecodedStreamBudget _sourceDecodeBudget;
    private long _totalPageBytes;
    private int _maximumPageBytes;
    private int _maximumRawGeneratedBytes;
    private int _maximumDecodedGeneratedBytes;
    private int _maximumOperations;
    private int _pageFormDraws;
    private int _maximumOperands;
    private int _contexts;
    private long _operations;
    private long _sourceOperations;
    private int _sourceContexts;
    private long _sourcePageWorkBytes;
    private long _sourceTotalWorkBytes;

    internal PdfFlattenedContentGrowth(Dictionary<int, PdfIndirectObject> objects, PdfLoadOptions? readOptions,
        int? firstGeneratedObject, CancellationToken cancellationToken, PdfDecodedStreamBudget? sourceDecodeBudget = null) {
        _objects = objects;
        _limits = PdfLoadOptions.Resolve(readOptions).Limits;
        _firstGeneratedObject = firstGeneratedObject;
        _sourceDecodeBudget = sourceDecodeBudget ?? new PdfDecodedStreamBudget(_limits);
        _cancellationToken = cancellationToken;
    }

    /// <summary>Admits retained normal appearances before generated output can increase shared read limits.</summary>
    internal static void ValidateSourceAppearances(PdfReadDocument source, CancellationToken cancellationToken) {
        var inspection = new PdfFlattenedContentGrowth(source.Objects, source.ReadOptions, firstGeneratedObject: null, cancellationToken, source.DecodedStreamBudget);
        foreach (PdfReadPage page in source.Pages) {
            cancellationToken.ThrowIfCancellationRequested();
            inspection._sourcePageWorkBytes = 0;
            page.VisitNormalAppearanceStreams((stream, resources) => {
                byte[] decoded = source.DecodedStreamBudget.Decode(stream, source.Objects,
                    source.ReadOptions.Limits.MaxDecodedStreamBytes, cancellationToken);
                if (++inspection._sourceContexts > inspection._limits.MaxPrintProductionContexts)
                    throw PdfReadLimit.Exceeded(nameof(inspection._limits.MaxPrintProductionContexts),
                        inspection._limits.MaxPrintProductionContexts, inspection._sourceContexts);
                long bytes = 0;
                int operations = 0, operands = 0;
                inspection.ChargeSourceContentWork(decoded.LongLength);
                inspection.VisitContent(PdfEncoding.Latin1GetString(decoded), resources, generated: false, depth: 0,
                    new HashSet<PdfStream> { stream }, ref bytes, ref operations, ref operands);
            }, cancellationToken);
        }
    }

    internal void AddPage(PdfDictionary page, PdfStream addedStream, int isolationBytes) {
        _cancellationToken.ThrowIfCancellationRequested();
        _sourcePageWorkBytes = 0;
        _pageFormDraws = 0;
        PdfDictionary? resources = page.Items.TryGetValue("Resources", out PdfObject? value)
            ? PdfObjectLookup.ResolveChainCancellable(_objects, value, _cancellationToken) as PdfDictionary : null;
        long pageBytes = addedStream.Data.LongLength + isolationBytes;
        int operations = isolationBytes == 0 ? 0 : 2;
        int operands = 0;
        _contexts += isolationBytes == 0 ? 1 : 3;
        _maximumRawGeneratedBytes = Math.Max(_maximumRawGeneratedBytes, addedStream.Data.Length);
        _maximumDecodedGeneratedBytes = Math.Max(_maximumDecodedGeneratedBytes, addedStream.Data.Length);
        VisitContent(PdfEncoding.Latin1GetString(addedStream.Data), resources, generated: true, depth: 0,
            new HashSet<PdfStream>(), ref pageBytes, ref operations, ref operands);
        _maximumPageBytes = Math.Max(_maximumPageBytes, (int)Math.Min(int.MaxValue, pageBytes));
        _totalPageBytes = checked(_totalPageBytes + pageBytes);
        // Reading the page back counts every form it draws as several content operations.
        _maximumOperations = Math.Max(_maximumOperations, checked(operations + _pageFormDraws * (PdfReadLimits.OperationsPerFormDraw - 1)));
        _maximumOperands = Math.Max(_maximumOperands, operands);
        _operations = checked(_operations + operations);
    }

    private void VisitContent(string content, PdfDictionary? resources, bool generated, int depth,
        HashSet<PdfStream> active, ref long pageBytes, ref int operations, ref int operands) {
        _cancellationToken.ThrowIfCancellationRequested();
        if (depth > _limits.MaxContentNestingDepth)
            throw PdfReadLimit.Exceeded(nameof(_limits.MaxContentNestingDepth), _limits.MaxContentNestingDepth, depth);
        var invoked = new List<(PdfStream Stream, bool Generated)>();
        int localOperations = 0, localOperands = 0;
        PdfDictionary? xObjects = resources is not null && resources.Items.TryGetValue("XObject", out PdfObject? xObjectValue)
            ? PdfObjectLookup.ResolveChainCancellable(_objects, xObjectValue, _cancellationToken) as PdfDictionary : null;
        // Reading the output weighs form draws, so a retained appearance has to pass the caller's limit with the same weight.
        PdfContentStreamInterpreter.Interpret(content,
            generated ? Math.Max(1, content.Length) : _limits.MaxContentOperations, operation => {
                _cancellationToken.ThrowIfCancellationRequested();
                if (!generated && ++_sourceOperations > _limits.MaxPrintProductionOperations)
                    throw PdfReadLimit.Exceeded(nameof(_limits.MaxPrintProductionOperations), _limits.MaxPrintProductionOperations, _sourceOperations);
                localOperations++;
                localOperands = checked(localOperands + operation.Operands.Count);
                if (operation.Name != "Do" || operation.Operands.Count != 1 || operation.Operands[0] is not string name ||
                    GetForm(xObjects, name) is not PdfStream stream) return;
                if (generated) _pageFormDraws++;
                // A nested form clipped to an empty box paints nothing and needs no stream decoding.
                if (PdfAppearancePlacement.IsKnownEmpty(stream.Dictionary,
                    value => PdfObjectLookup.ResolveChainCancellable(_objects, value, _cancellationToken), 1D, 1D)) return;
                invoked.Add((stream, _firstGeneratedObject.HasValue && xObjects!.Items[name] is PdfReference reference &&
                    reference.ObjectNumber >= _firstGeneratedObject.Value));
            }, maxNestingDepth: _limits.MaxContentNestingDepth, maxGraphicsStateDepth: _limits.MaxGraphicsStateDepth,
            maxOperands: generated ? Math.Max(1, content.Length) : _limits.MaxContentOperands,
            isForm: generated ? null : name => GetForm(xObjects, name) is not null);
        if (generated) {
            operations = checked(operations + localOperations);
            operands = checked(operands + localOperands);
        }
        foreach (var invocation in invoked) {
            _cancellationToken.ThrowIfCancellationRequested();
            if (!active.Add(invocation.Stream)) continue;
            try {
                if (!_decoded.TryGetValue(invocation.Stream, out byte[]? decoded)) {
                    decoded = invocation.Generated
                        ? Filters.StreamDecoder.Decode(invocation.Stream, _objects,
                            Math.Max(_limits.MaxDecodedStreamBytes, invocation.Stream.Data.Length), _cancellationToken)
                        : _sourceDecodeBudget.Decode(invocation.Stream, _objects, _limits.MaxDecodedStreamBytes, _cancellationToken);
                    _decoded.Add(invocation.Stream, decoded);
                    if (invocation.Generated) _maximumDecodedGeneratedBytes = Math.Max(_maximumDecodedGeneratedBytes, decoded.Length);
                }
                if (!invocation.Generated && ++_sourceContexts > _limits.MaxPrintProductionContexts)
                    throw PdfReadLimit.Exceeded(nameof(_limits.MaxPrintProductionContexts), _limits.MaxPrintProductionContexts, _sourceContexts);
                // Existing appearances were already part of an admitted source read. Validate them here,
                // but reserve additional output work only for content created by this mutation.
                if (invocation.Generated) {
                    pageBytes = checked(pageBytes + decoded.LongLength);
                    _contexts++;
                } else {
                    ChargeSourceContentWork(decoded.LongLength);
                }
                PdfDictionary? childResources = invocation.Stream.Dictionary.Items.TryGetValue("Resources", out PdfObject? childValue)
                    ? (PdfObjectLookup.ResolveChainCancellable(_objects, childValue, _cancellationToken) as PdfDictionary ?? resources) : resources;
                VisitContent(PdfEncoding.Latin1GetString(decoded), childResources, invocation.Generated, depth + 1,
                    active, ref pageBytes, ref operations, ref operands);
            } finally { active.Remove(invocation.Stream); }
        }
    }

    private PdfStream? GetForm(PdfDictionary? xObjects, string name) =>
        xObjects is not null && xObjects.Items.TryGetValue(name, out PdfObject? value) &&
        PdfObjectLookup.ResolveChainCancellable(_objects, value, _cancellationToken) is PdfStream form &&
        form.Dictionary.Get<PdfName>("Subtype")?.Name == "Form" ? form : null;

    private void ChargeSourceContentWork(long decodedBytes) {
        _sourcePageWorkBytes = checked(_sourcePageWorkBytes + decodedBytes);
        if (_sourcePageWorkBytes > _limits.MaxPageContentBytes)
            throw PdfReadLimit.Exceeded(nameof(_limits.MaxPageContentBytes),
                _limits.MaxPageContentBytes, _sourcePageWorkBytes);
        _sourceTotalWorkBytes = checked(_sourceTotalWorkBytes + decodedBytes);
        if (_sourceTotalWorkBytes > _limits.MaxRetainedContentBytes)
            throw PdfReadLimit.Exceeded(nameof(_limits.MaxRetainedContentBytes),
                _limits.MaxRetainedContentBytes, _sourceTotalWorkBytes);
    }

    internal PdfGeneratedOutputGrowth ToGrowth() {
        long generatedBytes = 0L;
        foreach (var entry in _objects) {
            _cancellationToken.ThrowIfCancellationRequested();
            if (entry.Key < _firstGeneratedObject || entry.Value.Value is not PdfStream stream) continue;
            generatedBytes = checked(generatedBytes + stream.Data.LongLength);
            _maximumRawGeneratedBytes = Math.Max(_maximumRawGeneratedBytes, stream.Data.Length);
            _maximumDecodedGeneratedBytes = Math.Max(_maximumDecodedGeneratedBytes, stream.Data.Length);
        }
        return new PdfGeneratedOutputGrowth(
            minimumRawStreamBytes: _maximumRawGeneratedBytes,
            minimumDecodedStreamBytes: _maximumDecodedGeneratedBytes,
            additionalTotalDecodedStreamBytes: generatedBytes,
            additionalPageContentBytes: _maximumPageBytes,
            additionalRetainedContentBytes: _totalPageBytes,
            additionalContentOperations: _maximumOperations,
            additionalContentOperands: _maximumOperands,
            additionalContentNestingDepth: _contexts == 0 ? 0 : 1,
            additionalPrintProductionContexts: _contexts,
            additionalPrintProductionOperations: (int)Math.Min(int.MaxValue, _operations * 2L));
    }
}
