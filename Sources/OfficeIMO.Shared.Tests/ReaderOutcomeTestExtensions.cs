using System.Collections.Concurrent;

namespace OfficeIMO.Reader;

internal static class ReaderOutcomeTestExtensions {
    // Collects every per-path outcome in input order through the public streaming batch API.
    internal static async Task<IReadOnlyList<ReaderDocumentReadOutcome>> ReadOutcomesAsync(
        this OfficeDocumentReader reader,
        IEnumerable<string> paths,
        ReaderOptions? options = null,
        ReaderBatchOptions? batchOptions = null,
        Action<ReaderDocumentReadOutcome>? onCompleted = null,
        CancellationToken cancellationToken = default) {
        var outcomes = new ConcurrentBag<ReaderDocumentReadOutcome>();
        await reader.ReadDocumentsAsCompletedAsync(
            paths,
            outcome => {
                outcomes.Add(outcome);
                onCompleted?.Invoke(outcome);
            },
            options,
            batchOptions,
            cancellationToken).ConfigureAwait(false);
        return outcomes.OrderBy(outcome => outcome.Index).ToArray();
    }
}
