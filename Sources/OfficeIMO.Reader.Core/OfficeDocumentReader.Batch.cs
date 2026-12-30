namespace OfficeIMO.Reader;

public sealed partial class OfficeDocumentReader {
    /// <summary>
    /// Asynchronously reads a set of files and returns every result in input path order.
    /// </summary>
    /// <remarks>
    /// All results are kept in memory until the last file is read. For thousands of files use
    /// <see cref="ReadDocumentsAsCompletedAsync"/>, which hands over each result as soon as it is ready.
    /// </remarks>
    /// <exception cref="ReaderBatchReadException">At least one document could not be read. The other documents are read
    /// first, and the exception carries the finished results together with the failure of each document.</exception>
    /// <exception cref="OfficeLimitExceededException">There are more documents than <see cref="ReaderBatchOptions.MaxDocuments"/>.
    /// Nothing was read.</exception>
    public async Task<IReadOnlyList<OfficeDocumentReadResult>> ReadDocumentsAsync(
        IEnumerable<string> paths,
        ReaderOptions? options = null,
        ReaderBatchOptions? batchOptions = null,
        CancellationToken cancellationToken = default) {
        options = NormalizeReadOptions(options);
        using var readScope = ReaderReadScope.Enter(options);
        var policy = new ReaderBatchReadPolicy(options, batchOptions);
        List<string> inputs = ReaderBatchExecutor.CollectInputs(paths, policy.BatchOptions, cancellationToken);
        var finished = new List<ReaderDocumentReadOutcome>(inputs.Count);
        Exception? stoppedBy = null;
        try {
            await ReaderBatchExecutor.ExecuteAsync(
                inputs,
                policy.BatchOptions,
                MaxConcurrentReads,
                (index, path, token) => ReadDocumentOutcomeAsync(index, path, options, policy, token),
                outcome => { lock (finished) finished.Add(outcome); },
                cancellationToken).ConfigureAwait(false);
        } catch (Exception exception) when (ReaderLimit.EndsOperation(exception)) {
            stoppedBy = exception;
        }

        finished.Sort((left, right) => left.Index.CompareTo(right.Index));
        if (stoppedBy != null || finished.Any(outcome => !outcome.Succeeded))
            throw new ReaderBatchReadException(finished.AsReadOnly(), inputs.Count, stoppedBy);
        return finished.Select(outcome => outcome.Document!).ToArray();
    }

    /// <summary>
    /// Asynchronously reads a set of files and reports each outcome without retaining completed document results for the
    /// lifetime of the whole batch. Use it for very large batches.
    /// </summary>
    /// <remarks>
    /// <paramref name="onCompleted"/> is invoked as individual reads finish and may run concurrently on worker
    /// threads. Callers that need input-ordered results can use <see cref="ReadDocumentsAsync"/>.
    /// A document that cannot be read, or is over a limit of its own, is a failed outcome and the batch continues.
    /// The batch ends early only when the caller cancels it, <paramref name="onCompleted"/> throws, or a
    /// <see cref="ReaderResourceLimits"/> or inspection budget that covers the whole batch is used up.
    /// </remarks>
    public async Task ReadDocumentsAsCompletedAsync(
        IEnumerable<string> paths,
        Action<ReaderDocumentReadOutcome> onCompleted,
        ReaderOptions? options = null,
        ReaderBatchOptions? batchOptions = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(onCompleted);
        options = NormalizeReadOptions(options);
        using var readScope = ReaderReadScope.Enter(options);
        var policy = new ReaderBatchReadPolicy(options, batchOptions);
        await ReaderBatchExecutor.ExecuteAsync(
            ReaderBatchExecutor.CollectInputs(paths, policy.BatchOptions, cancellationToken),
            policy.BatchOptions,
            MaxConcurrentReads,
            (index, path, token) => ReadDocumentOutcomeAsync(index, path, options, policy, token),
            onCompleted,
            cancellationToken).ConfigureAwait(false);
    }

    private async Task<ReaderDocumentReadOutcome> ReadDocumentOutcomeAsync(
        int index,
        string path,
        ReaderOptions options,
        ReaderBatchReadPolicy policy,
        CancellationToken cancellationToken) {
        try {
            OfficeDocumentReadResult document = await policy.ReadAsync(path, ReadDocumentAsync, cancellationToken)
                .ConfigureAwait(false);
            return new ReaderDocumentReadOutcome(index, path, document, error: null);
        } catch (Exception exception) when (!ReaderLimit.EndsOperation(exception) &&
            !(exception is OperationCanceledException && cancellationToken.IsCancellationRequested)) {
            // A handler can give up on one document with its own cancellation, for example after a timeout.
            return new ReaderDocumentReadOutcome(index, path, document: null, exception, ClassifyReadError(exception, path, options));
        }
    }
}
