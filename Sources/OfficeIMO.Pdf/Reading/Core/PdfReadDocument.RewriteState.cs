namespace OfficeIMO.Pdf;

internal sealed partial class PdfReadDocument {
    private PdfPageExtractor.CatalogRewriteState? _catalogRewriteState;
    private HashSet<int>? _pageActionOwners;
    private RewriteGraphValidation? _rewriteGraphValidation;
    private PdfPageExtractor.PageObjectWalk? _validatedPageWalk;

    /// <summary>
    /// Returns the catalog rewrite state shared by every page-transfer operation on this parse.
    /// Encrypted sources build a fresh state each time so no operation shares another's security handler.
    /// </summary>
    internal PdfPageExtractor.CatalogRewriteState GetCatalogRewriteState(CancellationToken cancellationToken) {
        if (Security.HasEncryption) {
            return PdfPageExtractor.ExtractCatalogRewriteState(_objects, _trailerRaw, this, cancellationToken);
        }

        PdfPageExtractor.CatalogRewriteState? state = Volatile.Read(ref _catalogRewriteState);
        if (state is not null) {
            return state;
        }

        // The retained state outlives this caller, so its deferred indexes must not observe the caller's token.
        state = PdfPageExtractor.ExtractCatalogRewriteState(_objects, _trailerRaw, cancellationToken, CancellationToken.None);
        state.SourceFileForm = PdfRewriteFileForm.Read(this);
        return Interlocked.CompareExchange(ref _catalogRewriteState, state, null) ?? state;
    }

    /// <summary>
    /// Returns the objects whose actions can depend on which pages an output keeps: those with a go-to action, an action
    /// chain, a destination on a page, or additional actions. Outputs with fewer pages look at these only.
    /// </summary>
    internal HashSet<int> GetPageActionOwners(CancellationToken cancellationToken) {
        HashSet<int>? owners = Volatile.Read(ref _pageActionOwners);
        if (owners is not null) return owners;
        owners = new HashSet<int>();
        foreach (PdfIndirectObject indirect in _objects.Values) {
            cancellationToken.ThrowIfCancellationRequested();
            if (indirect.Value is PdfDictionary dictionary &&
                (dictionary.Items.ContainsKey("AA") || DependsOnPages("A") || DependsOnPages("OpenAction"))) owners.Add(indirect.ObjectNumber);

            bool DependsOnPages(string key) => dictionary.Items.TryGetValue(key, out PdfObject? action) &&
                PdfObjectLookup.Resolve(_objects, action) switch {
                    PdfDictionary target => target.Items.ContainsKey("Next") || target.Get<PdfName>("S")?.Name == "GoTo",
                    PdfArray destination => destination.Items.Count > 0 && destination.Items[0] is PdfReference,
                    _ => false
                };
        }
        return Interlocked.CompareExchange(ref _pageActionOwners, owners, null) ?? owners;
    }

    /// <summary>
    /// Returns the retained outcome of rewrite object-graph validation, running <paramref name="validate"/> once.
    /// The validator returns the blocker message, or null when the graph can be rewritten.
    /// </summary>
    internal string? GetRewriteObjectGraphFailure(Func<PdfReadDocument, CancellationToken, string?> validate, CancellationToken cancellationToken) {
        RewriteGraphValidation? validation = Volatile.Read(ref _rewriteGraphValidation);
        if (validation is null) {
            validation = new RewriteGraphValidation(validate(this, cancellationToken));
            validation = Interlocked.CompareExchange(ref _rewriteGraphValidation, validation, null) ?? validation;
        }

        return validation.Failure;
    }

    /// <summary>
    /// Throws unless the file never defines any of the <paramref name="missing"/> objects, so that references to them are
    /// null (ISO 32000-2 7.3.10). An object that the file places somewhere but that can't be read there is damage instead.
    /// </summary>
    internal void RequireUndefined(ReadOnlyMemory<byte> pdf, IReadOnlyCollection<int> missing, CancellationToken cancellationToken) {
        if (missing.Count == 0) return;
        HashSet<int>? placed = RepairReport.HasLostPages ? null : PdfSyntax.ReadPlacedObjectNumbers(pdf, this, cancellationToken);
        foreach (int number in missing) {
            if (placed is null || placed.Contains(number) || _objects.ContainsKey(number)) throw PdfPageExtractor.BuildMissingObjectException(number);
        }
    }

    /// <summary>What the pages reached during graph validation, or null when the graph was not validated.</summary>
    internal PdfPageExtractor.PageObjectWalk? ValidatedPageWalk {
        get => Volatile.Read(ref _validatedPageWalk);
        set => Volatile.Write(ref _validatedPageWalk, value);
    }

    private sealed class RewriteGraphValidation {
        internal RewriteGraphValidation(string? failure) => Failure = failure;

        internal string? Failure { get; }
    }
}
