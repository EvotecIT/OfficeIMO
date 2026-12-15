namespace OfficeIMO.Reader;

public sealed partial class OfficeDocumentReader {
    /// <summary>
    /// Asynchronously reads a bounded set of files and reports each resilient outcome without retaining completed
    /// document results for the lifetime of the whole batch.
    /// </summary>
    /// <remarks>
    /// <paramref name="onCompleted"/> is invoked as individual reads finish and may run concurrently on worker
    /// threads. Callers that need input-ordered results should use <see cref="ReadDocumentsAsync"/>.
    /// Cancellation is never converted into a failed outcome.
    /// </remarks>
    public async Task ReadDocumentsAsCompletedAsync(
        IEnumerable<string> paths,
        Action<ReaderDocumentReadOutcome> onCompleted,
        ReaderOptions? options = null,
        ReaderBatchOptions? batchOptions = null,
        CancellationToken cancellationToken = default) {
        options = NormalizeReadOptions(options);
        using var readScope = ReaderReadScope.Enter(options);
        var policy = new ReaderBatchReadPolicy(options, batchOptions);
        await ReaderBatchExecutor.ExecuteAsCompletedAsync(
            paths,
            policy.BatchOptions,
            MaxConcurrentReads,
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
        } catch (OperationCanceledException) {
            throw;
        } catch (Exception exception) when (exception is not OfficeLimitExceededException { Owner: OfficeLimitOwners.Reader or OfficeLimitOwners.ReaderAdmission }) {
            return new ReaderDocumentReadOutcome(index, path, document: null, exception, ClassifyReadError(exception, path, options));
        }
    }
}
