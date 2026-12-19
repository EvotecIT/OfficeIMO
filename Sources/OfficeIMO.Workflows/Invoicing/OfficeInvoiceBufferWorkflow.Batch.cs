using OfficeIMO.Invoicing;
using OfficeIMO.Invoicing.Validation;

namespace OfficeIMO.Workflows;

public static partial class OfficeInvoiceBufferWorkflow {
    /// <summary>Executes a bounded invoice batch without a standards provider.</summary>
    public static Task<IReadOnlyList<OfficeInvoiceWorkflowResult>> RunBatchAsync(IEnumerable<OfficeInvoiceWorkflowRequest> requests,
        OfficeInvoiceWorkflowBatchOptions? options = null, CancellationToken cancellationToken = default) =>
        RunBatchCoreAsync(requests, options,
            null,
            cancellationToken);

    /// <summary>Executes a bounded invoice batch with an explicit standards provider.</summary>
    public static Task<IReadOnlyList<OfficeInvoiceWorkflowResult>> RunBatchAsync(IEnumerable<OfficeInvoiceWorkflowRequest> requests,
        OfficeInvoiceWorkflowBatchOptions? options, InvoiceValidator? validator, CancellationToken cancellationToken = default) =>
        RunBatchCoreAsync(requests, options, validator, cancellationToken);

    /// <summary>Preflights bounded immutable requests, then processes in input order. No item is executed when preflight exceeds a batch limit.</summary>
    private static async Task<IReadOnlyList<OfficeInvoiceWorkflowResult>> RunBatchCoreAsync(IEnumerable<OfficeInvoiceWorkflowRequest> requests,
        OfficeInvoiceWorkflowBatchOptions? options,
        InvoiceValidator? validator,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(requests);
        OfficeInvoiceWorkflowBatchOptions limits = (options ?? new OfficeInvoiceWorkflowBatchOptions()).Snapshot();
        cancellationToken.ThrowIfCancellationRequested();
        var captured = new List<OfficeInvoiceWorkflowRequest>();
        long inputBytes = 0;
        foreach (OfficeInvoiceWorkflowRequest request in requests) {
            cancellationToken.ThrowIfCancellationRequested();
            if (request == null) throw new ArgumentException("Invoice batches cannot contain null requests.", nameof(requests));
            if (captured.Count == limits.MaxRequests) throw new OfficeLimitExceededException("invoice", nameof(limits.MaxRequests), limits.MaxRequests, message: "Invoice batch exceeds its request limit.");
            if (request.InputByteLength > limits.MaxInputBytes - inputBytes) throw new OfficeLimitExceededException("invoice", nameof(limits.MaxInputBytes), limits.MaxInputBytes, message: "Invoice batch exceeds its combined input-byte limit.");
            inputBytes += request.InputByteLength;
            captured.Add(request);
        }
        var results = new List<OfficeInvoiceWorkflowResult>(captured.Count);
        long outputBytes = 0;
        foreach (OfficeInvoiceWorkflowRequest request in captured) {
            cancellationToken.ThrowIfCancellationRequested();
            OfficeInvoiceWorkflowResult result = await RunAsync(request,
            validator,
            cancellationToken).ConfigureAwait(false);
            cancellationToken.ThrowIfCancellationRequested();
            if (result.RetainedOutputBytes > limits.MaxOutputBytes - outputBytes) {
                var diagnostics = new OperationDiagnostics();
                diagnostics.AddRange(result.Diagnostics);
                diagnostics.Add(new InvoiceDiagnostic("INV-WORKFLOW-BATCH-OUTPUT", "This artifact would exceed the batch's combined output-byte limit; no bytes from this item are returned.", "Output"));
                result = new OfficeInvoiceWorkflowResult(request, result.InputSha256, false, result.Source, result.ModelValidation, diagnostics.ToList()
                    , result.StandardsValidation
                );
            } else outputBytes += result.RetainedOutputBytes;
            results.Add(result);
            if (!result.Succeeded && !limits.ContinueOnFailure) break;
        }
        return results.AsReadOnly();
    }
}
