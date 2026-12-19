using OfficeIMO.Core.Internal;

namespace OfficeIMO;

internal static partial class OfficeBatchExecutor {
    private static string GetPendingStagePath(string output, string stageId) {
        if (!Guid.TryParseExact(stageId, "N", out _)) throw new InvalidDataException("Batch publication identity is invalid.");
        return Path.Combine(Path.GetDirectoryName(output)!, "." + stageId + ".conversion" + Path.GetExtension(output));
    }

    private static async Task CompletePublicationAsync(OfficeBatchOptions settings, string input, string output,
        string receiptPath, OfficeBatchReceipt receipt, CancellationToken token, IOfficePublicationGuard? hostGuard,
        string? resourceRoot, string? resourceIdentity) {
        if (receipt.OutputSha256 == null) throw new InvalidDataException("Completed batch output has no recorded hash.");
        EnsureNoLinks(output);
        if (File.Exists(output)) {
            if (await HashFileAsync(output, settings.OutputDirectory, "MaxOutputBytes", settings.MaxOutputBytes, token).ConfigureAwait(false) != receipt.OutputSha256)
                throw new InvalidDataException("Completed batch output changed; no automatic replacement is allowed.");
        } else {
            if (receipt.PendingStageId == null)
                throw new InvalidDataException("Completed batch output is missing; no automatic retry is allowed.");
            string staged = GetPendingStagePath(output, receipt.PendingStageId);
            if (hostGuard != null && !await hostGuard.CanPublishAsync(output, false, token).ConfigureAwait(false))
                throw new UnauthorizedAccessException("Batch output is protected by the host publication policy.");
            await VerifyResourcesAsync(resourceRoot, input, resourceIdentity, settings.MaxInputBytes, token).ConfigureAwait(false);
            if (await HashFileAsync(input, settings.InputDirectory ?? Path.GetDirectoryName(input)!, "MaxInputBytes", settings.MaxInputBytes, token).ConfigureAwait(false) != receipt.InputSha256)
                throw new InvalidDataException("Batch source changed before publication; no output was replaced.");
            EnsureNoLinks(staged);
            if (!File.Exists(staged) ||
                await HashFileAsync(staged, settings.OutputDirectory, "MaxOutputBytes", settings.MaxOutputBytes, token).ConfigureAwait(false) != receipt.OutputSha256)
                throw new InvalidDataException("Pending batch PDF is missing or changed; no output was replaced.");
            EnsureNoLinks(staged);
            EnsureNoLinks(output);
            token.ThrowIfCancellationRequested();
            if (!OfficeFileCommit.TryCommitTemporaryFileIfAbsent(staged, output))
                throw new IOException("The batch output destination is already claimed; completion was not recorded.");
            // Confirm the published path before clearing the intent, including replacement
            // races after the last stage check. A mismatch retains the recovery record.
            EnsureNoLinks(output);
            if (await HashFileAsync(output, settings.OutputDirectory, "MaxOutputBytes", settings.MaxOutputBytes, CancellationToken.None).ConfigureAwait(false) != receipt.OutputSha256)
                throw new InvalidDataException("Published batch PDF differs from its recorded artifact; completion was not recorded.");
        }
        await VerifyResourcesAsync(resourceRoot, input, resourceIdentity, settings.MaxInputBytes, token).ConfigureAwait(false);
        // A crash after the move is reconciled by verifying the final artifact on restart.
        if (receipt.PendingStageId != null)
            StoreReceipt(receiptPath, receipt with { PendingStageId = null });
    }
}
