using OfficeIMO.Archives.Rar5;
using OfficeIMO.Core.Internal.Cabinet;

namespace OfficeIMO.Archives;

public sealed partial class ArchiveInspection {
    /// <summary>Stages complete selected members to a private temporary file and returns them in request order
    /// only after the entire selection verifies. Shared folders and RAR5 predecessors are processed once.
    /// MaxTemporaryBytes covers the selected output and the peak BCJ2 intermediate storage.
    /// The batch owns its read-only streams and temporary file independently of this inspection.</summary>
    /// <param name="ordinals">Distinct source ordinals from the inventory.</param>
    /// <param name="maxSelectedBytes">Maximum aggregate selected output. The inspection's MaxTemporaryBytes also applies.</param>
    /// <param name="cancellationToken">Cancellation for planning, decoding and verification.</param>
    public ArchiveReadBatch ReadMembersToTemporaryStorage(IReadOnlyList<int> ordinals, long maxSelectedBytes,
        CancellationToken cancellationToken = default) {
        ArgumentOutOfRangeException.ThrowIfNegative(maxSelectedBytes);
        lock (_gate) {
            ArchiveReadPlan plan = PlanRead(ordinals, cancellationToken, out Rar5Archive.ReadSelection? rar5Plan);
            ArchiveLimits.Check(plan.SelectedBytes, maxSelectedBytes, nameof(maxSelectedBytes));
            long maximumFolderTemporaryBytes = 0;
            if (_sevenZip is { } sevenZip) {
                // Folder decoders run sequentially while the selected output stays on disk.
                foreach (ArchiveInspectionEntry entry in plan.Entries) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (entry.FolderOrdinal is int folder)
                        maximumFolderTemporaryBytes = Math.Max(maximumFolderTemporaryBytes, sevenZip.Folder(folder).TemporaryBytes);
                }
            }
            long temporaryBytes = plan.SelectedBytes;
            ArchiveLimits.Add(ref temporaryBytes, maximumFolderTemporaryBytes, _limits.TemporaryBytes,
                nameof(ArchiveInspectionOptions.MaxTemporaryBytes));
            long remainingExpansion = _limits.Expanded - _readBytes;
            ArchiveLimits.Check(_tar != null ? plan.SelectedBytes : plan.DecodedBytes, remainingExpansion,
                nameof(ArchiveInspectionOptions.MaxExpandedBytes));
            ArchiveLimits.Check(plan.DecompressionWorkBytes, _limits.DecompressionWork.MaximumBytes - DecompressionWorkBytes,
                nameof(ArchiveInspectionOptions.MaxDecompressionWorkBytes));
            _limits.Operation.CheckRead(plan.SelectedBytes, plan.DecodedBytes, plan.DecompressionWorkBytes);
            cancellationToken.ThrowIfCancellationRequested();
            if (plan.Entries.Count == 0) return new ArchiveReadBatch(new List<ArchiveReadMember>(), 0, 0, 0);

            long decodedBefore = _readBytes, workBefore = DecompressionWorkBytes;
            var spool = new ArchiveBatchSpool(plan.Entries, cancellationToken);
            try {
                if (rar5Plan != null) StageRar5Members(rar5Plan, spool, cancellationToken);
                else if (_sevenZip != null) StageSevenZipMembers(plan, spool, cancellationToken);
                else if (Format is ArchiveFormat.Cab or ArchiveFormat.Msi) StageCabinetMembers(plan, spool, cancellationToken);
                else foreach (ArchiveInspectionEntry entry in plan.Entries) {
                    cancellationToken.ThrowIfCancellationRequested();
                    CopyMemberToPrivateSink(entry, entry.Length, spool.Destination(entry.Ordinal), cancellationToken);
                }

                List<ArchiveReadMember> members = spool.Complete(plan.Entries, cancellationToken);
                cancellationToken.ThrowIfCancellationRequested();
                long decoded = _tar != null ? plan.DecodedBytes : _readBytes - decodedBefore;
                return new ArchiveReadBatch(members, plan.SelectedBytes, decoded, DecompressionWorkBytes - workBefore, spool);
            } catch { spool.Dispose(); throw; }
        }
    }

    private void StageRar5Members(Rar5Archive.ReadSelection plan, ArchiveBatchSpool spool, CancellationToken token) {
        Rar5Archive archive = _rar5!;
        archive.AdmitSelection(plan, token);
        long before = archive.Expanded;
        try {
            archive.CopySelectedPayloads(plan, (ordinal, copy) => copy(spool.Destination(ordinal)), token);
        } finally { _readBytes += archive.Expanded - before; }
    }

    private void StageSevenZipMembers(ArchiveReadPlan plan, ArchiveBatchSpool spool, CancellationToken token) {
        SevenZip.SevenZipArchive archive = _sevenZip!;
        _limits.Operation.Select(plan.SelectedBytes);
        long before = archive.Expanded;
        try {
            foreach (var group in plan.Entries.Where(entry => entry.FolderOrdinal.HasValue).GroupBy(entry => entry.FolderOrdinal!.Value)) {
                token.ThrowIfCancellationRequested();
                archive.CopyVerifiedFolderMembersTo(group.Key, group.ToArray(), spool.Destination,
                    _limits.Expanded - _readBytes - (archive.Expanded - before), token);
            }
        } finally { _readBytes += archive.Expanded - before; }
    }

    private void StageCabinetMembers(ArchiveReadPlan plan, ArchiveBatchSpool spool, CancellationToken token) {
        _limits.Operation.Select(plan.SelectedBytes);
        try {
            foreach (var group in plan.Entries.GroupBy(entry => (entry.CabinetName, entry.FolderOrdinal))) {
                token.ThrowIfCancellationRequested();
                ArchiveInspectionEntry first = group.First();
                long remaining = _limits.Expanded - _readBytes;
                ArchiveLimits.Add(ref _readBytes, first.FolderExpandedBytes!.Value, _limits.Expanded,
                    nameof(ArchiveInspectionOptions.MaxExpandedBytes));
                string cabinet = first.CabinetName == null ? string.Empty : first.CabinetName.Substring(1);
                _cabinets[cabinet].CopyFolderMembers(group.Select(entry => entry.CabinetOrdinal!.Value).ToArray(),
                    group.Select(entry => spool.Destination(entry.Ordinal)).ToArray(), remaining, _limits.DecompressionWork, token);
            }
        } catch (OfficeCabinetException error) { throw _limits.Translate(error, directoryMaximum: _directoryRecords); }
    }
}
