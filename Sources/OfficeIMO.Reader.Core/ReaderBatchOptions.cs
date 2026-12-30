namespace OfficeIMO.Reader;

/// <summary>
/// Bounds multi-document asynchronous Reader execution.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class ReaderBatchOptions {
    /// <summary>Optional combined source-byte allowance. Reads run in input order when set so each native admission is bounded by the remaining allowance.</summary>
    /// <remarks>Owner defaults and per-file ceilings still apply. Resilient batches report sources that do not fit as failed outcomes; strict batches throw. Directory packages use their native bounded reader and reported snapshot length.</remarks>
    public long? MaxTotalBytes { get; set; }

    /// <summary>
    /// Maximum number of document reads in flight. Null uses the reader's configured limit.
    /// </summary>
    public int? MaxDegreeOfParallelism { get; set; }

    /// <summary>
    /// Maximum number of input documents accepted by one batch. There is no limit by default. A batch with more documents
    /// is refused before the first one is read.
    /// </summary>
    public int MaxDocuments { get; set; } = int.MaxValue;
}

internal static class ReaderBatchExecutor {
    /// <summary>Checks the batch settings and collects the inputs, so a batch that is too large fails before any work.</summary>
    internal static List<string> CollectInputs(IEnumerable<string> paths, ReaderBatchOptions? options, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(paths);
        int maxDocuments = options?.MaxDocuments ?? int.MaxValue;
        if (maxDocuments < 1) {
            throw new ArgumentOutOfRangeException(nameof(options), "MaxDocuments must be greater than 0.");
        }
        if (options?.MaxDegreeOfParallelism < 1) {
            throw new ArgumentOutOfRangeException(nameof(options), "MaxDegreeOfParallelism must be greater than 0 when specified.");
        }

        var inputs = new List<string>();
        foreach (string path in paths) {
            cancellationToken.ThrowIfCancellationRequested();
            if (inputs.Count >= maxDocuments) {
                throw ReaderLimit.Document(nameof(ReaderBatchOptions.MaxDocuments), maxDocuments,
                    $"Batch input exceeds MaxDocuments ({maxDocuments}). No document was read. Raise MaxDocuments in the batch options to read more.");
            }
            if (string.IsNullOrWhiteSpace(path)) {
                throw new ArgumentException("Batch paths cannot contain null or empty values.", nameof(paths));
            }

            inputs.Add(path);
        }
        return inputs;
    }

    internal static async Task ExecuteAsync(
        IReadOnlyList<string> inputs,
        ReaderBatchOptions? options,
        int maxDegreeOfParallelism,
        Func<int, string, CancellationToken, Task<ReaderDocumentReadOutcome>> readAsync,
        Action<ReaderDocumentReadOutcome> onCompleted,
        CancellationToken cancellationToken) {
        if (inputs.Count == 0) return;
        int degree = Math.Min(options?.MaxDegreeOfParallelism ?? maxDegreeOfParallelism, maxDegreeOfParallelism);
        int nextIndex = -1;
        using var linkedCancellation = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        var workers = new Task[Math.Min(degree, inputs.Count)];

        for (int workerIndex = 0; workerIndex < workers.Length; workerIndex++) {
            workers[workerIndex] = RunWorkerAsync();
        }

        await Task.WhenAll(workers).ConfigureAwait(false);

        async Task RunWorkerAsync() {
            try {
                while (true) {
                    linkedCancellation.Token.ThrowIfCancellationRequested();
                    int index = Interlocked.Increment(ref nextIndex);
                    if (index >= inputs.Count) {
                        return;
                    }

                    onCompleted(await readAsync(index, inputs[index], linkedCancellation.Token).ConfigureAwait(false));
                }
            } catch {
                linkedCancellation.Cancel();
                throw;
            }
        }
    }
}
