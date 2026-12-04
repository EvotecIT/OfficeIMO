using OfficeIMO.Archives.RarLegacy;
using OfficeIMO.Archives.Rar5;
using OfficeIMO.Core.Internal.Cabinet;

namespace OfficeIMO.Archives;

public sealed partial class ArchiveInspection {
    /// <summary>Stages complete selected members to a private temporary file and returns them in request order
    /// only after the entire selection verifies. Shared folders and RAR solid predecessors are processed once.
    /// MaxTemporaryBytes covers the peak combined size of the output file and the active folder's BCJ2 intermediate files.
    /// The batch owns its read-only streams and temporary file independently of this inspection.</summary>
    /// <param name="ordinals">Distinct source ordinals from the inventory.</param>
    /// <param name="maxSelectedBytes">Maximum aggregate selected output. The inspection's MaxTemporaryBytes also applies.</param>
    /// <param name="cancellationToken">Cancellation for planning, decoding and verification.</param>
    public ArchiveReadBatch ReadMembersToTemporaryStorage(IReadOnlyList<int> ordinals, long maxSelectedBytes,
        CancellationToken cancellationToken = default) =>
        ReadMembersToTemporaryStorage(ordinals, maxSelectedBytes, cancellationToken, skipUnsupportedLegacyProfiles: false);

    /// <summary>Stages discovered legacy RAR members once, omitting only deferred unsupported codec profiles.</summary>
    internal ArchiveReadBatch ReadDiscoveredLegacyRarMembersToTemporaryStorage(IReadOnlyList<int> ordinals, long maxSelectedBytes,
        CancellationToken cancellationToken) =>
        ReadMembersToTemporaryStorage(ordinals, maxSelectedBytes, cancellationToken, skipUnsupportedLegacyProfiles: true);

    private ArchiveReadBatch ReadMembersToTemporaryStorage(IReadOnlyList<int> ordinals, long maxSelectedBytes,
        CancellationToken cancellationToken, bool skipUnsupportedLegacyProfiles) {
        ArgumentOutOfRangeException.ThrowIfNegative(maxSelectedBytes);
        lock (_gate) {
            if (skipUnsupportedLegacyProfiles && Format != ArchiveFormat.RarLegacy)
                throw new InvalidOperationException("The discovered legacy RAR selection requires a legacy RAR archive.");
            ArchiveReadPlan plan = PlanRead(ordinals, cancellationToken, out Rar5Archive.ReadSelection? rar5Plan,
                out RarLegacyArchive.ReadSelection? rarLegacyPlan);
            ArchiveLimits.Check(plan.SelectedBytes, maxSelectedBytes, nameof(maxSelectedBytes));
            ArchiveLimits.Check(plan.SelectedBytes, _limits.TemporaryBytes, nameof(ArchiveInspectionOptions.MaxTemporaryBytes));
            var sevenZipFolders = _sevenZip is { } sevenZip
                ? PlanSevenZipStaging(sevenZip, plan.Entries, cancellationToken)
                : null;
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
                IReadOnlyList<ArchiveInspectionEntry> verifiedEntries = plan.Entries;
                long selectedBytes = plan.SelectedBytes;
                if (rar5Plan != null) StageRar5Members(rar5Plan, spool, cancellationToken);
                else if (rarLegacyPlan != null) {
                    if (skipUnsupportedLegacyProfiles)
                        verifiedEntries = StageDiscoveredSolidLegacyMembers(plan.Entries, rarLegacyPlan, spool, cancellationToken, out selectedBytes);
                    else CopyRarLegacySelection(rarLegacyPlan, (ordinal, copy) => copy(spool.Destination(ordinal)), cancellationToken);
                } else if (sevenZipFolders != null) StageSevenZipMembers(plan, sevenZipFolders, spool, cancellationToken);
                else if (Format is ArchiveFormat.Cab or ArchiveFormat.Msi) StageCabinetMembers(plan, spool, cancellationToken);
                else if (skipUnsupportedLegacyProfiles)
                    verifiedEntries = StageDiscoveredLegacyMembers(plan.Entries, spool, cancellationToken, out selectedBytes);
                else foreach (ArchiveInspectionEntry entry in plan.Entries) {
                    cancellationToken.ThrowIfCancellationRequested();
                    CopyMemberToPrivateSink(entry, entry.Length, spool.Destination(entry.Ordinal), cancellationToken);
                }

                List<ArchiveReadMember> members = spool.Complete(verifiedEntries, cancellationToken);
                cancellationToken.ThrowIfCancellationRequested();
                long decoded = _tar != null ? plan.DecodedBytes : _readBytes - decodedBefore;
                return new ArchiveReadBatch(members, selectedBytes, decoded, DecompressionWorkBytes - workBefore, spool);
            } catch { spool.Dispose(); throw; }
        }
    }

    private IReadOnlyList<ArchiveInspectionEntry> StageDiscoveredSolidLegacyMembers(IReadOnlyList<ArchiveInspectionEntry> entries,
        RarLegacyArchive.ReadSelection selection, ArchiveBatchSpool spool, CancellationToken token, out long selectedBytes) {
        var verified = new HashSet<int>();
        CopyRarLegacySelection(selection, (ordinal, copy) => {
            copy(spool.Destination(ordinal));
            verified.Add(ordinal);
        }, token, skipUnsupportedProfiles: true);
        var ordered = new List<ArchiveInspectionEntry>(verified.Count);
        selectedBytes = 0;
        foreach (ArchiveInspectionEntry entry in entries) {
            token.ThrowIfCancellationRequested();
            if (!verified.Contains(entry.Ordinal)) continue;
            ordered.Add(entry);
            selectedBytes = checked(selectedBytes + entry.Length);
        }
        return ordered;
    }

    private List<ArchiveInspectionEntry> StageDiscoveredLegacyMembers(IReadOnlyList<ArchiveInspectionEntry> entries,
        ArchiveBatchSpool spool, CancellationToken token, out long selectedBytes) {
        var verified = new List<ArchiveInspectionEntry>(entries.Count);
        selectedBytes = 0;
        foreach (ArchiveInspectionEntry entry in entries) {
            token.ThrowIfCancellationRequested();
            try {
                CopyRarLegacyMember(entry.Ordinal, spool.Destination(entry.Ordinal), token);
            } catch (Rar29Decoder.UnsupportedProfileException) {
                continue;
            }
            verified.Add(entry);
            selectedBytes = checked(selectedBytes + entry.Length);
        }
        return verified;
    }

    private void StageRar5Members(Rar5Archive.ReadSelection plan, ArchiveBatchSpool spool, CancellationToken token) {
        Rar5Archive archive = _rar5!;
        archive.AdmitSelection(plan, token);
        long before = archive.Expanded;
        try {
            archive.CopySelectedPayloads(plan, (ordinal, copy) => copy(spool.Destination(ordinal)), token);
        } finally { _readBytes += archive.Expanded - before; }
    }

    private List<StagedSevenZipFolder> PlanSevenZipStaging(SevenZip.SevenZipArchive archive,
        IReadOnlyList<ArchiveInspectionEntry> entries, CancellationToken token) {
        var folders = new List<StagedSevenZipFolder>();
        var byOrdinal = new Dictionary<int, StagedSevenZipFolder>();
        long outputEnd = 0;
        foreach (ArchiveInspectionEntry entry in entries) {
            token.ThrowIfCancellationRequested();
            outputEnd = checked(outputEnd + entry.Length);
            if (entry.FolderOrdinal is not int ordinal) continue;
            if (!byOrdinal.TryGetValue(ordinal, out var folder)) {
                folder = new StagedSevenZipFolder(ordinal);
                byOrdinal.Add(ordinal, folder);
                folders.Add(folder);
            }
            folder.Members.Add(entry);
            if (entry.Length != 0) folder.OutputEnd = outputEnd;
        }

        // The spool grows to the highest written extent, including gaps between members of one folder.
        // Each folder releases its intermediate files before the next folder starts.
        long outputExtent = 0;
        foreach (StagedSevenZipFolder folder in folders) {
            token.ThrowIfCancellationRequested();
            outputExtent = Math.Max(outputExtent, folder.OutputEnd);
            long temporaryBytes = outputExtent;
            ArchiveLimits.Add(ref temporaryBytes, archive.Folder(folder.Ordinal).TemporaryBytes, _limits.TemporaryBytes,
                nameof(ArchiveInspectionOptions.MaxTemporaryBytes));
        }
        return folders;
    }

    private sealed class StagedSevenZipFolder(int ordinal) {
        internal int Ordinal { get; } = ordinal;
        internal List<ArchiveInspectionEntry> Members { get; } = new();
        internal long OutputEnd { get; set; }
    }

    private void StageSevenZipMembers(ArchiveReadPlan plan, List<StagedSevenZipFolder> folders,
        ArchiveBatchSpool spool, CancellationToken token) {
        SevenZip.SevenZipArchive archive = _sevenZip!;
        _limits.Operation.Select(plan.SelectedBytes);
        long before = archive.Expanded;
        try {
            foreach (StagedSevenZipFolder folder in folders) {
                token.ThrowIfCancellationRequested();
                archive.CopyVerifiedFolderMembersTo(folder.Ordinal, folder.Members, spool.Destination,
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
