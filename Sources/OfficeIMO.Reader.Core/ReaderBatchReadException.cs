namespace OfficeIMO.Reader;

/// <summary>
/// Thrown by <see cref="OfficeDocumentReader.ReadDocumentsAsync"/> after the batch when at least one document could not be
/// read. The finished results are in <see cref="Outcomes"/>.
/// </summary>
/// <remarks>
/// The inner exception is the first failure in input order, or the <see cref="ReaderResourceLimits"/> budget that ended the
/// batch early. Cancellation is reported as an <see cref="OperationCanceledException"/> instead.
/// </remarks>
public sealed class ReaderBatchReadException : Exception {
    internal ReaderBatchReadException(IReadOnlyList<ReaderDocumentReadOutcome> outcomes, int documentCount, Exception? stoppedBy)
        : base(CreateMessage(outcomes, documentCount, stoppedBy), stoppedBy ?? outcomes.First(outcome => !outcome.Succeeded).Error) {
        Outcomes = outcomes;
        DocumentCount = documentCount;
    }

    /// <summary>Every document that was read or failed, in input order. Documents that were never started have no outcome.</summary>
    public IReadOnlyList<ReaderDocumentReadOutcome> Outcomes { get; }

    /// <summary>Number of documents in the batch, including any that were not started.</summary>
    public int DocumentCount { get; }

    private static string CreateMessage(IReadOnlyList<ReaderDocumentReadOutcome> outcomes, int documentCount, Exception? stoppedBy) {
        ReaderDocumentReadOutcome[] failures = outcomes.Where(outcome => !outcome.Succeeded).ToArray();
        string message = $"{outcomes.Count - failures.Length} of {documentCount} documents were read; their results are in Outcomes. ";
        if (failures.Length > 0) message += $"{failures.Length} failed, first '{failures[0].Path}': {failures[0].Error!.Message} ";
        if (stoppedBy != null) message += $"The batch stopped before the end: {stoppedBy.Message}";
        return message.TrimEnd();
    }
}
