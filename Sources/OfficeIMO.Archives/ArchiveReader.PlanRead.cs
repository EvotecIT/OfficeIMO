using OfficeIMO.Archives.Rar5;
using OfficeIMO.Archives.RarLegacy;
using OfficeIMO.Archives.SevenZip;

namespace OfficeIMO.Archives {
    public sealed partial class ArchiveReader {
        /// <summary>Plans a grouped read from immutable inventory without decoding, checking payload checksums,
        /// consuming quotas or reserving future capacity. Shared CAB and 7z folders and required RAR solid prefixes
        /// count once each. Separate OpenRead calls can repeat their processing cost. Ordinals must be distinct and readable.
        /// The detached plan survives inspection disposal; actual reads still enforce their current limits.</summary>
        /// <param name="ordinals">Distinct source ordinals in the desired result order.</param>
        /// <param name="cancellationToken">Cancellation while validating and summing the selection.</param>
        /// <exception cref="ArgumentException">The selection repeats an ordinal or exceeds the inventory count.</exception>
        /// <exception cref="ArgumentOutOfRangeException">An ordinal is outside the inventory.</exception>
        /// <exception cref="NotSupportedException">A selected source or compression is unsupported.</exception>
        /// <exception cref="OfficePasswordException">A selected encrypted ZIP, 7z or RAR member has no password.</exception>
        public ArchiveReadPlan PlanRead(IReadOnlyList<int> ordinals, CancellationToken cancellationToken = default) {
            try { return PlanRead(ordinals, cancellationToken, out _, out _); } catch (InvalidDataException error) { throw ArchiveCorruption.From(error); }
        }

        private ArchiveReadPlan PlanRead(IReadOnlyList<int> ordinals, CancellationToken cancellationToken,
            out Rar5Archive.ReadSelection? rar5Plan, out RarLegacyArchive.ReadSelection? rarLegacyPlan) {
            lock (_gate) {
                ThrowIfDisposed(); cancellationToken.ThrowIfCancellationRequested();
                ArgumentNullException.ThrowIfNull(ordinals);
                if (ordinals.Count > Entries.Count) throw new ArgumentException("The request exceeds the inventory count.", nameof(ordinals));
                var entries = new ArchiveEntry[ordinals.Count];
                var selectedOrdinals = new int[entries.Length];
                var seen = new ArchiveOrdinalCheck(selectedOrdinals);
                var folders = new HashSet<(string Cabinet, int Folder)>();
                HashSet<(int Power, string Salt)>? plannedSevenZipKeys = null;
                HashSet<string>? plannedLegacyKeys = null;
                long selected = 0, decoded = 0, compressed = 0, work = 0, frames = 0;
                for (int index = 0; index < entries.Length; index++) {
                    cancellationToken.ThrowIfCancellationRequested();
                    int ordinal = ordinals[index];
                    if (ordinal < 0 || ordinal >= Entries.Count) throw new ArgumentOutOfRangeException(nameof(ordinals));
                    if (!seen.Add(ordinal)) throw new ArgumentException("A source ordinal is repeated.", nameof(ordinals));
                    var entry = Entries[ordinal];
                    ThrowIfRarLegacyStructureInvalid(entry);
                    ThrowIfRar5StructureInvalid(entry);
                    if (entry.Diagnostic?.Code == SevenZipAes.PasswordRequired) throw SevenZipAes.MissingPassword(entry.RawName);
                    if (entry.Diagnostic?.Code == Rar5EncryptionRecord.PasswordRequired)
                        throw Rar5EncryptionRecord.MissingPassword(entry.RawName);
                    if (entry.Diagnostic?.Code == RarLegacyArchive.PasswordRequired) throw RarLegacyArchive.MissingPassword(entry.RawName);
                    if (entry.Diagnostic is { Code: ZipArchiveContent.PasswordRequired } password)
                        throw new OfficePasswordException(OfficeLimitOwners.Archives, OfficePasswordFailureReason.Required, password.Message, item: entry.RawName);
                    if (entry.Diagnostic != null) throw new NotSupportedException(entry.Diagnostic.Code + ": " + entry.Diagnostic.Message);
                    entries[index] = entry;
                    selected = checked(selected + entry.Length);
                    if (Kind == ArchiveFormatKind.Zip) {
                        _limits.CheckEntry(entry.Length);
                        decoded = checked(decoded + entry.Length);
                        compressed = checked(compressed + entry.CompressedLength!.Value);
                        work = checked(work + ZipArchiveContent.Work(_zipRecords![ordinal]));
                    } else if (_tar != null) {
                        if (_limits.DeferTarEntrySizeLimitUntilRead) _limits.CheckEntry(entry.Length);
                        decoded = checked(decoded + TarDecodedBytes(entry));
                        compressed = checked(compressed + (entry.CompressedLength ?? 0));
                        work = checked(work + entry.Length);
                    } else if (_package != null) {
                        decoded = checked(decoded + _package.ReadExpansion(ordinal));
                        compressed = checked(compressed + _package.ReadInput(ordinal));
                        work = checked(work + _package.WorkFor(ordinal));
                    } else if (_rar5 != null || _rarLegacy?.HasSolidGroups == true) {
                        continue;
                    } else if (_rarLegacy != null) {
                        _limits.CheckEntry(entry.Length);
                        decoded = checked(decoded + entry.Length);
                        compressed = checked(compressed + entry.CompressedLength!.Value);
                        work = checked(work + _rarLegacy.MemberWork(ordinal) + _rarLegacy.KeyWork(ordinal, plannedLegacyKeys ??= new()));
                        if (index == 0) work = checked(work + _rarLegacy.PendingFooterWork);
                    } else if (_sevenZip != null) {
                        _limits.CheckEntry(entry.Length);
                        if (entry.FolderOrdinal is int folder && folders.Add((string.Empty, folder))) {
                            var sourceFolder = _sevenZip.Folder(folder);
                            decoded = checked(decoded + sourceFolder.Size);
                            compressed = checked(compressed + sourceFolder.PackedSize);
                            if (sourceFolder.IsEncrypted) plannedSevenZipKeys ??= new();
                            work = checked(work + _sevenZip.MinimumReadWork(sourceFolder, plannedSevenZipKeys));
                        }
                    } else {
                        string cabinet = entry.CabinetName == null ? string.Empty : entry.CabinetName.Substring(1);
                        if (!folders.Add((cabinet, entry.FolderOrdinal!.Value))) continue;
                        var member = _cabinets[cabinet].Members[entry.CabinetOrdinal!.Value];
                        decoded = checked(decoded + member.FolderExpandedBytes);
                        compressed = checked(compressed + member.FolderCompressedBytes);
                        work = checked(work + member.FolderDecompressionWorkBytes);
                        frames = checked(frames + member.FolderFrameCount);
                    }
                }
                rar5Plan = _rar5?.PlanSelection(selectedOrdinals, cancellationToken);
                rarLegacyPlan = _rarLegacy?.HasSolidGroups == true
                    ? _rarLegacy.PlanSelection(selectedOrdinals, cancellationToken)
                    : null;
                if (rar5Plan != null) {
                    decoded = rar5Plan.Expanded;
                    compressed = rar5Plan.Packed;
                    work = rar5Plan.MinimumWork;
                } else if (rarLegacyPlan != null) {
                    decoded = rarLegacyPlan.Expanded;
                    compressed = rarLegacyPlan.Packed;
                    work = rarLegacyPlan.MinimumWork;
                }
                cancellationToken.ThrowIfCancellationRequested();
                return new ArchiveReadPlan(entries, selected, decoded, compressed, work,
                    _sevenZip == null ? folders.Count : 0, frames, _sevenZip == null ? 0 : folders.Count);
            }
        }
    }
}
