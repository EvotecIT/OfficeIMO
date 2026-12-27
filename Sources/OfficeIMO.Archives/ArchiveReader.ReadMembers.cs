using OfficeIMO.Core.Internal.Cabinet;

namespace OfficeIMO.Archives;

public sealed partial class ArchiveReader {
    /// <summary>Reads selected complete members in request order, decoding each selected CAB or 7z folder
    /// and each required RAR solid prefix once.
    /// Raw duplicate names and MSI aliases remain separate. Selected payload size, ordinals and source support are checked
    /// before decoding. A corruption, limit or cancellation failure returns no batch or partial member.
    /// The inspection's cumulative expansion and frame-processing work limits also apply. A batch owns its read-only streams
    /// independently of this reader. With <see cref="ArchiveMemberStorage.Memory"/>, memory includes retained selected bytes,
    /// input and decoder buffers; limits are not a peak-RSS guarantee. With <see cref="ArchiveMemberStorage.TemporaryFile"/>
    /// the members are staged to one private temporary file owned by the batch, and
    /// <see cref="ArchiveReaderOptions.MaxTemporaryBytes"/> covers the peak combined size of that file and the active folder's
    /// BCJ2 intermediate files.</summary>
    /// <param name="ordinals">Distinct source ordinals from Entries. Their order determines the returned member order.</param>
    /// <param name="maxSelectedBytes">Finite maximum aggregate selected payload bytes retained in this batch; zero permits only empty members.</param>
    /// <param name="storage">Where the selected members are held.</param>
    /// <param name="cancellationToken">Cancellation for preflight, folder decoding and selected payload copies.</param>
    /// <exception cref="OfficeLimitExceededException">The selected payload or remaining expansion/work allowance is exhausted.</exception>
    /// <exception cref="ArgumentException">An ordinal is repeated or the request exceeds the inventory count.</exception>
    /// <exception cref="ArgumentOutOfRangeException">A size limit is negative or an ordinal is outside the inventory.</exception>
    /// <exception cref="NotSupportedException">A selected source or compression cannot be read.</exception>
    /// <exception cref="OfficeInvalidFileException">Selected payloads exceed their limit, decoded content is corrupt or a cumulative inspection limit is exceeded.</exception>
    public ArchiveReadBatch ReadMembers(IReadOnlyList<int> ordinals, long maxSelectedBytes,
        ArchiveMemberStorage storage = ArchiveMemberStorage.Memory, CancellationToken cancellationToken = default) {
        if (storage == ArchiveMemberStorage.TemporaryFile) {
            try { return ReadMembersToTemporaryStorage(ordinals, maxSelectedBytes, cancellationToken, skipUnsupportedLegacyProfiles: false); }
            catch (InvalidDataException error) { throw ArchiveCorruption.From(error); }
        }
        if (storage != ArchiveMemberStorage.Memory) throw new ArgumentOutOfRangeException(nameof(storage));
        try {
            lock (_gate) {
                ThrowIfDisposed(); cancellationToken.ThrowIfCancellationRequested();
                ArgumentNullException.ThrowIfNull(ordinals);
                if (Kind == ArchiveFormatKind.Zip) return ReadZipMembers(ordinals, maxSelectedBytes, cancellationToken);
                if (_rar5 != null) return ReadRar5Batch(ordinals, maxSelectedBytes, cancellationToken);
                if (_rarLegacy?.HasSolidGroups == true) return ReadRarLegacySolidBatch(ordinals, maxSelectedBytes, cancellationToken);
                if (HasIndependentMembers) return ReadIndependentBatch(ordinals, maxSelectedBytes, cancellationToken);
                if (_sevenZip != null) return ReadSevenZipBatch(ordinals, maxSelectedBytes, cancellationToken);
                ArgumentOutOfRangeException.ThrowIfNegative(maxSelectedBytes);
                int count = ordinals.Count;
                if (count > Entries.Count) throw new ArgumentException("The request exceeds the inventory count.", nameof(ordinals));
                var entries = new ArchiveEntry[count];
                var seen = new HashSet<int>();
                var groups = new Dictionary<(string Cabinet, int Folder), SelectedFolder>();
                var orderedGroups = new List<SelectedFolder>();
                long selectedBytes = 0;
                long expandedBytes = 0;
                for (int index = 0; index < count; index++) {
                    cancellationToken.ThrowIfCancellationRequested();
                    int ordinal = ordinals[index];
                    if (ordinal < 0 || ordinal >= Entries.Count) throw new ArgumentOutOfRangeException(nameof(ordinals));
                    if (!seen.Add(ordinal)) throw new ArgumentException("A source ordinal is repeated.", nameof(ordinals));
                    ArchiveEntry entry = Entries[ordinal];
                    if (entry.Diagnostic != null) throw new NotSupportedException(entry.Diagnostic.Code + ": " + entry.Diagnostic.Message);
                    _limits.CheckEntry(entry.Length);
                    ArchiveLimits.Add(ref selectedBytes, entry.Length, maxSelectedBytes, "maxSelectedBytes");
                    entries[index] = entry;
                    string cabinetKey = entry.CabinetName == null ? string.Empty : entry.CabinetName.Substring(1);
                    var key = (cabinetKey, entry.FolderOrdinal!.Value);
                    if (!groups.TryGetValue(key, out SelectedFolder? group)) {
                        group = new SelectedFolder(_cabinets[cabinetKey], entry.FolderExpandedBytes!.Value);
                        groups.Add(key, group); orderedGroups.Add(group);
                        ArchiveLimits.Add(ref expandedBytes, group.ExpandedBytes, _limits.Expanded - _readBytes, "MaxExpandedBytes");
                    }
                    group.Ordinals.Add(entry.CabinetOrdinal!.Value); group.ResultIndexes.Add(index);
                }
                cancellationToken.ThrowIfCancellationRequested();
                _limits.Operation.Select(selectedBytes);
                var payloads = new byte[count][];
                long workBefore = _limits.DecompressionWork.ConsumedBytes;
                try {
                    foreach (SelectedFolder group in orderedGroups) {
                        cancellationToken.ThrowIfCancellationRequested();
                        long remaining = _limits.Expanded - _readBytes;
                        // Reserve only folders actually attempted. A later failure never exposes earlier payloads.
                        ArchiveLimits.Add(ref _readBytes, group.ExpandedBytes, _limits.Expanded, "MaxExpandedBytes");
                        byte[][] bytes = group.Cabinet.ReadFolderMembers(group.Ordinals, remaining, _limits.DecompressionWork, cancellationToken);
                        for (int index = 0; index < bytes.Length; index++) {
                            cancellationToken.ThrowIfCancellationRequested();
                            int resultIndex = group.ResultIndexes[index];
                            if (bytes[index].LongLength != entries[resultIndex].Length)
                                throw ArchiveCorruption.Create("Member length differs from its declared complete size.");
                            payloads[resultIndex] = bytes[index];
                        }
                    }
                } catch (OfficeCabinetException exception) { throw _limits.Translate(exception); }
                var members = new List<ArchiveReadMember>(count);
                try {
                    for (int index = 0; index < count; index++) {
                        cancellationToken.ThrowIfCancellationRequested();
                        members.Add(new ArchiveReadMember(entries[index], new MemoryStream(payloads[index], writable: false)));
                    }
                    cancellationToken.ThrowIfCancellationRequested();
                    return new ArchiveReadBatch(members, selectedBytes, expandedBytes, _limits.DecompressionWork.ConsumedBytes - workBefore);
                } catch {
                    foreach (ArchiveReadMember member in members) member.Content.Dispose();
                    throw;
                }
            }
        } catch (InvalidDataException error) { throw ArchiveCorruption.From(error); }
    }

    private sealed class SelectedFolder {
        internal SelectedFolder(OfficeCabinetArchiveReader.ICabinetInspection cabinet, long expandedBytes) {
            Cabinet = cabinet; ExpandedBytes = expandedBytes;
        }
        internal OfficeCabinetArchiveReader.ICabinetInspection Cabinet { get; }
        internal long ExpandedBytes { get; }
        internal List<int> Ordinals { get; } = new();
        internal List<int> ResultIndexes { get; } = new();
    }
}
