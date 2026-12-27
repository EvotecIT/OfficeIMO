namespace OfficeIMO.Email.Store;

/// <summary>A match with its summary, or an item that could not be tested because reading it failed.</summary>
internal readonly struct EmailStoreSearchCandidate {
    internal EmailStoreSearchCandidate(EmailStoreItemReference reference, EmailStoreItemSummary? summary = null,
        Exception? error = null, EmailStoreTextFields matchedFields = EmailStoreTextFields.None, string? snippet = null) {
        Reference = reference; Summary = summary; Error = error; MatchedFields = matchedFields; Snippet = snippet;
    }
    internal EmailStoreItemReference Reference { get; }
    internal EmailStoreItemSummary? Summary { get; }
    internal Exception? Error { get; }
    internal EmailStoreTextFields MatchedFields { get; }
    internal string? Snippet { get; }
}

public sealed partial class EmailStore {
    private const int SearchProgressInterval = 100;
    private SortedMatches? _continuedMatches;

    /// <summary>
    /// Returns one page of the items that match a query, with what stopped the search, the items it could not read and the
    /// position of the next page.
    /// </summary>
    /// <remarks>
    /// <para>Bodies, recipients and attachment names are read only when <see cref="EmailStoreQuery.Terms"/> has entries.</para>
    /// <para>From the second page of a sorted query on, the store keeps the matches until the last page, so further pages do
    /// not scan it again. Each of them checks that the source is unchanged. That takes a complete read of the source for a
    /// directory or a caller's stream, and only its length and write time for a file that this store opened. A change to
    /// such a file that keeps both is noticed at the last page, which compares the complete file again.</para>
    /// </remarks>
    /// <param name="query">Conditions, order and bounds.</param>
    /// <param name="progress">Receives the number of items read so far as <see cref="OfficeProgress.CompletedCount"/>, every 100 items and at the end.</param>
    /// <param name="cancellationToken">Cancels the search.</param>
    /// <exception cref="ArgumentException">The query is invalid, or its checkpoint belongs to another query or a changed store.</exception>
    /// <exception cref="InvalidOperationException">The source changed while it was searched.</exception>
    public EmailStoreSearchReport Search(EmailStoreQuery query, IProgress<OfficeProgress>? progress = null,
        CancellationToken cancellationToken = default) {
        var plan = new EmailStoreSearchPlan(query);
        ThrowIfDisposed();
        if (plan.Scope.FolderId.HasValue) FolderCatalog.Get(plan.Scope.FolderId.Value);
        cancellationToken.ThrowIfCancellationRequested();
        return plan.Sort.Count > 0
            ? SearchSorted(plan, progress, cancellationToken)
            : SearchInStoreOrder(plan, progress, cancellationToken);
    }

    /// <summary>Streams the matches of a query in store order as they are found, without collecting them.</summary>
    /// <remarks>
    /// Items are read while the result is enumerated. If an item cannot be read, the enumeration throws after every earlier
    /// match has been returned. It ends at the result or scan limit without reading further and does not report which limit
    /// ended it; use <see cref="Search"/> when that matters.
    /// </remarks>
    /// <param name="query">Conditions and bounds. <see cref="EmailStoreQuery.Sort"/> must be empty.</param>
    /// <param name="cancellationToken">Cancels the enumeration.</param>
    /// <exception cref="ArgumentException">The query is invalid or has a sort order.</exception>
    public IEnumerable<EmailStoreSearchResult> EnumerateMatches(EmailStoreQuery query,
        CancellationToken cancellationToken = default) =>
        EnumerateCandidates(query, canSkip: null, cancellationToken)
            .Select(match => new EmailStoreSearchResult(match.Reference, match.Summary!, match.MatchedFields, match.Snippet));

    /// <summary>
    /// Streams matches together with the items that cannot be read, in store order. An error that
    /// <paramref name="canSkip"/> accepts is returned with its item and doesn't count as a match; any other is thrown.
    /// </summary>
    internal IEnumerable<EmailStoreSearchCandidate> EnumerateCandidates(EmailStoreQuery query,
        Func<Exception, bool>? canSkip, CancellationToken cancellationToken) {
        var plan = new EmailStoreSearchPlan(query);
        ThrowIfDisposed();
        if (plan.Sort.Count > 0) {
            throw new ArgumentException("Matches are streamed in store order. Use Search for a query with Sort.", nameof(query));
        }
        long start = 0;
        if (plan.ContinueFrom != null) {
            plan.ContinueFrom.Validate(plan, GetDurableSourceFingerprint(cancellationToken));
            start = plan.ContinueFrom.ItemOffset;
        }
        return ScanItems(plan, start, plan.MaxResults, state: null, canSkip, cancellationToken);
    }

    /// <summary>All matches of a selection in its order. Throws on an unreadable item, so that none is left out unnoticed.</summary>
    internal IReadOnlyList<EmailStoreSearchResult> SelectAll(EmailStoreQuery query, out int itemsScanned,
        out bool stoppedAtItemLimit, CancellationToken cancellationToken) {
        EmailStoreQuery selection = query.Clone();
        selection.MaxResults = int.MaxValue;
        selection.ContinueOnError = false;
        selection.Resumable = false;
        string fingerprint = GetDurableSourceFingerprint(cancellationToken);
        EmailStoreSearchReport report = Search(selection, cancellationToken: cancellationToken);
        EnsureDurableSourceFingerprintUnchanged(fingerprint, cancellationToken);
        itemsScanned = report.ItemsScanned;
        stoppedAtItemLimit = report.StoppedAtItemLimit;
        return report.Results;
    }

    private EmailStoreSearchReport SearchInStoreOrder(EmailStoreSearchPlan plan, IProgress<OfficeProgress>? progress,
        CancellationToken cancellationToken) {
        // Summaries alone are cheap to read, so the source is identified only when a later page needs it.
        bool identifyFirst = plan.ContinueFrom != null || plan.Resumable && plan.Terms.Count > 0;
        string? fingerprint = identifyFirst ? GetDurableSourceFingerprint(cancellationToken) : null;
        DateTime? writeTime = GetOwnedFileWriteTime();
        plan.ContinueFrom?.Validate(plan, fingerprint!);
        long start = plan.ContinueFrom?.ItemOffset ?? 0;

        var state = new SearchState(progress, plan);
        var results = new List<EmailStoreSearchResult>();
        using (plan.Terms.Count > 0 ? BeginBulkRead(cancellationToken) : BeginBulkSummaryRead(cancellationToken)) {
            foreach (EmailStoreSearchCandidate match in ScanItems(plan, start, plan.MaxResults, state, CanSkip(plan), cancellationToken)) {
                if (match.Error != null) {
                    state.AddSkipped(match);
                    continue;
                }
                results.Add(new EmailStoreSearchResult(match.Reference, match.Summary!, match.MatchedFields, match.Snippet,
                    fingerprint != null && plan.Terms.Count > 0
                        ? EmailStoreSearchCheckpoint.AfterItem(plan, start + state.ItemsScanned, fingerprint) : null));
            }
            cancellationToken.ThrowIfCancellationRequested();
            // The end of the bulk read compares the source, so report before it.
            state.Report();
        }
        EmailStoreSearchCheckpoint? next = null;
        if (fingerprint != null) EnsureDurableSourceFingerprintUnchanged(fingerprint, cancellationToken);
        if (plan.Resumable && (state.StoppedAtItemLimit || state.StoppedAtResultLimit)) {
            if (fingerprint == null) {
                if (GetOwnedFileWriteTime() != writeTime) throw ChangedDuringSearch();
                fingerprint = GetDurableSourceFingerprint(cancellationToken);
            }
            next = EmailStoreSearchCheckpoint.AfterItem(plan, start + state.ItemsScanned, fingerprint);
        }
        return new EmailStoreSearchReport(results.AsReadOnly(), WithResumeHint(plan, state.Diagnostics, state.StoppedAtItemLimit || state.StoppedAtResultLimit), state.ItemsScanned, state.ItemsSkipped,
            state.StoppedAtItemLimit, state.StoppedAtResultLimit, next);
    }

    private EmailStoreSearchReport SearchSorted(EmailStoreSearchPlan plan, IProgress<OfficeProgress>? progress,
        CancellationToken cancellationToken) {
        if (plan.ContinueFrom != null && _continuedMatches is { } kept && StringComparer.Ordinal.Equals(kept.Signature, plan.Signature)) {
            if (IsUnchangedSince(kept, cancellationToken)) {
                EmailStoreSearchReport page = CreatePage(plan, kept);
                if (page.NextCheckpoint != null) return page;
                // The length and the write time do not show every change, so the last page compares the complete source once more.
                _continuedMatches = null;
                if (kept.WriteTime.HasValue) EnsureDurableSourceFingerprintUnchanged(kept.SourceFingerprint!, cancellationToken);
                return page;
            }
            _continuedMatches = null;
        }

        DateTime? writeTime = GetOwnedFileWriteTime();
        string? fingerprint = plan.Resumable ? GetDurableSourceFingerprint(cancellationToken) : null;
        plan.ContinueFrom?.Validate(plan, fingerprint!);
        var state = new SearchState(progress, plan);
        var rows = new List<EmailStoreQueryRow>();
        using (plan.Terms.Count > 0 ? BeginBulkRead(cancellationToken) : BeginBulkSummaryRead(cancellationToken)) {
            foreach (EmailStoreSearchCandidate match in ScanItems(plan, 0, int.MaxValue, state, CanSkip(plan), cancellationToken)) {
                if (match.Error != null) state.AddSkipped(match);
                else rows.Add(new EmailStoreQueryRow(match.Reference, match.Summary!, match.MatchedFields, match.Snippet));
            }
        }
        cancellationToken.ThrowIfCancellationRequested();
        rows.Sort(plan.Compare);
        state.Report();
        var matches = new SortedMatches(plan.Signature, fingerprint, writeTime, rows, state);
        EmailStoreSearchReport first = CreatePage(plan, matches);
        if (fingerprint != null) EnsureDurableSourceFingerprintUnchanged(fingerprint, cancellationToken);
        if (plan.ContinueFrom != null) _continuedMatches = first.NextCheckpoint == null ? null : matches;
        return first;
    }

    private static EmailStoreSearchReport CreatePage(EmailStoreSearchPlan plan, SortedMatches matches) {
        List<EmailStoreQueryRow> rows = matches.Rows;
        int start = 0;
        if (plan.ContinueFrom != null) {
            plan.ContinueFrom.Validate(plan, matches.SourceFingerprint!);
            IReadOnlyList<object?> values = plan.ContinueFrom.DecodeSortValues(plan);
            // The rows are in the order of the query, so those after the last row of the previous page are at the end.
            int end = rows.Count;
            while (start < end) {
                int middle = start + (end - start) / 2;
                if (CompareToContinuation(rows[middle], values, plan.Sort) > 0) end = middle;
                else start = middle + 1;
            }
        }
        int count = Math.Min(plan.MaxResults, rows.Count - start);
        var results = new EmailStoreSearchResult[count];
        for (int index = 0; index < count; index++) {
            EmailStoreQueryRow row = rows[start + index];
            results[index] = new EmailStoreSearchResult(row.Reference, row.Summary, row.MatchedFields, row.Snippet,
                matches.SourceFingerprint == null ? null
                    : EmailStoreSearchCheckpoint.AfterMatch(plan, row, matches.SourceFingerprint));
        }
        bool hasMore = start + count < rows.Count;
        return new EmailStoreSearchReport(Array.AsReadOnly(results), WithResumeHint(plan, matches.Diagnostics, hasMore), matches.ItemsScanned,
            matches.ItemsSkipped, matches.StoppedAtItemLimit, hasMore,
            hasMore && count > 0 ? results[count - 1].ResumeAfter : null, rows.Count);
    }

    private static IReadOnlyList<EmailDiagnostic> WithResumeHint(EmailStoreSearchPlan plan, IReadOnlyList<EmailDiagnostic> diagnostics,
        bool hasMore) => plan.Resumable || !hasMore ? diagnostics : Array.AsReadOnly(diagnostics.Concat(new[] {
            EmailDiagnostic.ForStore("EMAIL_STORE_SEARCH_NOT_RESUMABLE",
                "The search ended at a limit and cannot be continued. Set Resumable on the query to get a checkpoint for the next page, or raise the limit.",
                OfficeDiagnosticSeverity.Information)
        }).ToArray());

    // Only a caller that reports the limits passes a state and reads one reference beyond them.
    private IEnumerable<EmailStoreSearchCandidate> ScanItems(EmailStoreSearchPlan plan, long startOffset, int maxResults,
        SearchState? state, Func<Exception, bool>? canSkip, CancellationToken cancellationToken) {
        EmailStoreEnumerationOptions enumeration = plan.Scope.ToEnumeration(
            (int)Math.Min(int.MaxValue, startOffset + plan.MaxItemsScanned + 1L));
        int scanned = 0, found = 0;
        using IEnumerator<EmailStoreItemReference> references = EnumerateItems(enumeration, cancellationToken).GetEnumerator();
        for (long passed = 0; passed < startOffset; passed++) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!references.MoveNext()) yield break;
        }
        while (references.MoveNext()) {
            cancellationToken.ThrowIfCancellationRequested();
            EmailStoreItemReference reference = references.Current;
            scanned++;
            state?.Advance();
            EmailStoreSearchCandidate? candidate = null;
            try {
                candidate = TestItem(plan, reference, cancellationToken);
            } catch (Exception exception) when (canSkip != null && canSkip(exception)) {
                candidate = new EmailStoreSearchCandidate(reference, error: exception);
            }
            if (candidate.HasValue) {
                if (candidate.Value.Error == null) found++;
                yield return candidate.Value;
            }
            if (found >= maxResults) {
                if (state != null) state.StoppedAtResultLimit = references.MoveNext();
                yield break;
            }
            if (scanned >= plan.MaxItemsScanned) {
                if (state != null) state.StoppedAtItemLimit = references.MoveNext();
                yield break;
            }
        }
    }

    private EmailStoreSearchCandidate? TestItem(EmailStoreSearchPlan plan, EmailStoreItemReference reference,
        CancellationToken cancellationToken) {
        EmailStoreItemSummary summary = ReadSummary(reference, cancellationToken);
        if (!plan.Matches(new EmailStoreQueryRow(reference, summary))) return null;
        if (plan.Terms.Count == 0) return new EmailStoreSearchCandidate(reference, summary);
        IReadOnlyList<SearchFieldText> fields = ReadSearchFields(reference, summary, plan, cancellationToken);
        return TryMatch(fields, plan, out EmailStoreTextFields matchedFields, out string? snippet)
            ? new EmailStoreSearchCandidate(reference, summary, matchedFields: matchedFields, snippet: snippet)
            : null;
    }

    private static Func<Exception, bool>? CanSkip(EmailStoreSearchPlan plan) => plan.ContinueOnError
        ? exception => exception is InvalidDataException || exception is NotSupportedException ||
            exception is KeyNotFoundException || exception is OfficeLimitExceededException { Owner: OfficeLimitOwners.EmailStore }
        : null;

    private bool IsUnchangedSince(SortedMatches matches, CancellationToken cancellationToken) =>
        matches.WriteTime.HasValue && _stream.Length == SourceLength && GetOwnedFileWriteTime() == matches.WriteTime ||
        StringComparer.Ordinal.Equals(GetDurableSourceFingerprint(cancellationToken), matches.SourceFingerprint);

    /// <summary>Write time of a store file that this store opened, or null for a directory or a stream of the caller.</summary>
    private DateTime? GetOwnedFileWriteTime() => _leaveOpen || _backend is MailboxDirectoryStoreSessionBackend
        ? null : EmailStoreSourceGuard.GetWriteTime(_stream);

    private void EnsureDurableSourceFingerprintUnchanged(string expected, CancellationToken cancellationToken) {
        if (!StringComparer.Ordinal.Equals(expected, GetDurableSourceFingerprint(cancellationToken))) throw ChangedDuringSearch();
    }

    private static InvalidOperationException ChangedDuringSearch() => new InvalidOperationException(
        "The email store source changed during the search. Discard the results and the checkpoint and search again.");

    private static int CompareToContinuation(EmailStoreQueryRow row, IReadOnlyList<object?> values, IReadOnlyList<EmailStoreSort> sorts) {
        for (int index = 0; index < sorts.Count; index++) {
            int result = sorts[index].CompareValues(sorts[index].Field.Read(row), values[index]);
            if (result != 0) return result;
        }
        return 0;
    }

    /// <summary>Counters, skipped items and progress of one scan.</summary>
    private sealed class SearchState {
        private readonly IProgress<OfficeProgress>? _progress;
        private readonly string _skippedCode;
        private readonly List<EmailDiagnostic> _diagnostics = new List<EmailDiagnostic>();
        internal SearchState(IProgress<OfficeProgress>? progress, EmailStoreSearchPlan plan) {
            _progress = progress;
            _skippedCode = plan.Terms.Count > 0 ? "EMAIL_STORE_CONTENT_SEARCH_ITEM_SKIPPED" : "EMAIL_STORE_SEARCH_ITEM_SKIPPED";
            Diagnostics = _diagnostics.AsReadOnly();
        }

        internal IReadOnlyList<EmailDiagnostic> Diagnostics { get; }
        internal int ItemsScanned { get; private set; }
        internal int ItemsSkipped => _diagnostics.Count;
        internal bool StoppedAtItemLimit { get; set; }
        internal bool StoppedAtResultLimit { get; set; }

        internal void Advance() {
            ItemsScanned++;
            if (ItemsScanned % SearchProgressInterval == 0) Report();
        }

        internal void AddSkipped(EmailStoreSearchCandidate item) => _diagnostics.Add(EmailDiagnostic.ForStore(
            _skippedCode,
            item.Error!.Message,
            item.Error is OfficeLimitExceededException ? OfficeDiagnosticSeverity.Warning : OfficeDiagnosticSeverity.Error,
            string.Concat("item/", item.Reference.Id.Value)));

        internal void Report() => _progress?.Report(new OfficeProgress(OfficeProgressStage.Rendering, ItemsScanned));
    }

    /// <summary>All matches of one sorted query in its order, with the state of the source they were read from.</summary>
    private sealed class SortedMatches {
        internal SortedMatches(string signature, string? sourceFingerprint, DateTime? writeTime, List<EmailStoreQueryRow> rows,
            SearchState state) {
            Signature = signature;
            SourceFingerprint = sourceFingerprint;
            WriteTime = writeTime;
            Rows = rows;
            Diagnostics = state.Diagnostics;
            ItemsScanned = state.ItemsScanned;
            ItemsSkipped = state.ItemsSkipped;
            StoppedAtItemLimit = state.StoppedAtItemLimit;
        }

        internal string Signature { get; }
        internal string? SourceFingerprint { get; }
        internal DateTime? WriteTime { get; }
        internal List<EmailStoreQueryRow> Rows { get; }
        internal IReadOnlyList<EmailDiagnostic> Diagnostics { get; }
        internal int ItemsScanned { get; }
        internal int ItemsSkipped { get; }
        internal bool StoppedAtItemLimit { get; }
    }
}
