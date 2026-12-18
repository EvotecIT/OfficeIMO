namespace OfficeIMO.Pdf;

public sealed partial class PdfDocument {
    /// <summary>Assesses several mutation families against one shared preflight snapshot.</summary>
    /// <remarks>
    /// This is a portfolio view over the existing mutation planner, not a second capability table.
    /// It explains which workflows can be offered for one input before any mutation is attempted.
    /// </remarks>
    public PdfMutationPortfolioReport AssessMutations(IEnumerable<PdfMutationOperation>? operations = null, IEnumerable<string>? fieldNames = null, PdfMutationExecutionPreference executionPreference = PdfMutationExecutionPreference.Auto, CancellationToken cancellationToken = default) =>
        AssessMutations(operations, fieldNames, ReadOptions, executionPreference, cancellationToken);

    internal PdfMutationPortfolioReport AssessMutations(IEnumerable<PdfMutationOperation>? operations, IEnumerable<string>? fieldNames, PdfLoadOptions? options, PdfMutationExecutionPreference executionPreference = PdfMutationExecutionPreference.Auto, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var requestedSet = new HashSet<PdfMutationOperation>();
        if (operations is not null) {
            foreach (PdfMutationOperation operation in operations) {
                cancellationToken.ThrowIfCancellationRequested();
                requestedSet.Add(operation);
            }
        } else {
#pragma warning disable CA2263 // Generic Enum.GetValues is unavailable on netstandard2.0 and net472.
            foreach (PdfMutationOperation operation in global::OfficeIMO.Internal.EnumCompat.GetValues<PdfMutationOperation>())
                requestedSet.Add(operation);
#pragma warning restore CA2263
        }
        cancellationToken.ThrowIfCancellationRequested();
        PdfMutationOperation[] requested = requestedSet.OrderBy(static operation => operation).ToArray();
        if (requested.Length == 0) throw new ArgumentException("At least one mutation operation is required.", nameof(operations));

        List<string>? requestedFieldNames = null;
        if (fieldNames is not null) {
            requestedFieldNames = new List<string>();
            foreach (string fieldName in fieldNames) {
                cancellationToken.ThrowIfCancellationRequested();
                requestedFieldNames.Add(fieldName);
            }
        }
        cancellationToken.ThrowIfCancellationRequested();
        var snapshot = GetPreflightSnapshot(options, cancellationToken);
        byte[] bytes = PdfDocumentSource.GetWholeArrayOrCopy(snapshot.Bytes);
        var plans = new PdfMutationPlan[requested.Length];
        for (int index = 0; index < requested.Length; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            plans[index] = PdfMutationPlanner.Plan(
                snapshot.Preflight, bytes, requested[index], requestedFieldNames,
                executionPreference, snapshot.Options, cancellationToken: cancellationToken);
        }
        cancellationToken.ThrowIfCancellationRequested();
        return new PdfMutationPortfolioReport(snapshot.Preflight, Array.AsReadOnly(plans));
    }

}
