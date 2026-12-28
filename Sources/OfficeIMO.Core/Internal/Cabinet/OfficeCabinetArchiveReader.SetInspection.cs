namespace OfficeIMO.Core.Internal.Cabinet;

internal static partial class OfficeCabinetArchiveReader {
    /// <summary>Indexes separate immutable cabinet buffers in caller order without decoding their contents.</summary>
    internal static SetInspection InspectSet(IReadOnlyList<byte[]> volumes, long maxExpandedBytes, long maxEntryBytes,
        int maxEntries, OfficeCabinetDirectoryBudget directoryBudget, CancellationToken token) {
        ArgumentNullException.ThrowIfNull(volumes);
        ValidateLimits(maxExpandedBytes, maxEntryBytes, maxEntries);
        if (volumes.Count == 0 || volumes.Count > 65536) throw new ArgumentOutOfRangeException(nameof(volumes));
        return new SetInspection(volumes, maxExpandedBytes, maxEntryBytes, maxEntries, directoryBudget, token);
    }

    internal sealed class SetInspection : ICabinetInspection {
        private readonly List<SetFolder> _folders = new();
        private readonly List<SetMember> _files = new();

        internal SetInspection(IReadOnlyList<byte[]> volumes, long maxExpandedBytes, long maxEntryBytes, int maxEntries,
            OfficeCabinetDirectoryBudget budget, CancellationToken token) {
            Directory? previousDirectory = null;
            var outgoing = new List<FileHeader>();
            long fileBytes = 0;
            long expandedBytes = 0;
            for (int index = 0; index < volumes.Count; index++) {
                token.ThrowIfCancellationRequested();
                byte[] data = volumes[index] ?? throw new ArgumentException("A cabinet volume is null.", nameof(volumes));
                var reader = new Reader(data, maxExpandedBytes, maxEntryBytes, maxEntries, token, new OfficeCabinetWorkBudget());
                reader.ValidateHeader();
                budget.Consume(reader.UInt16(26) + (long)reader.UInt16(28));
                Directory current = reader.ReadDirectory(orderedSet: true);
                ValidateVolume(current, previousDirectory, index, volumes.Count);
                bool incoming = current.Files.Any(file => IsIncoming(file.FolderIndex));
                bool continues = current.Files.Any(file => IsOutgoing(file.FolderIndex));
                if (incoming != (outgoing.Count != 0) || incoming && index == 0 || continues && index == volumes.Count - 1)
                    throw Error("CAB_CONTINUATION", "Cabinet member continuation does not match the ordered set.");

                int firstFolder = _folders.Count - (incoming ? 1 : 0);
                ReadVolumeMembers(current, firstFolder, outgoing, maxEntries, maxExpandedBytes, ref fileBytes, token);
                var extents = new List<(int Start, int End)>(current.Folders.Length);
                for (int local = 0; local < current.Folders.Length; local++) {
                    token.ThrowIfCancellationRequested();
                    FolderHeader folder = current.Folders[local];
                    bool fromPrevious = local == 0 && incoming;
                    bool toNext = local == current.Folders.Length - 1 && continues;
                    SetFolder logical = fromPrevious ? _folders[firstFolder] : new SetFolder(folder.Compression);
                    if (!fromPrevious) _folders.Add(logical);
                    budget.Consume(folder.BlockCount);
                    extents.Add(reader.ReadSetFragment(current, folder, logical, fromPrevious, toNext,
                        maxExpandedBytes, ref expandedBytes));
                }
                CheckFolderExtents(extents);
                previousDirectory = current;
            }
            Members = BuildInventory(token);
        }

        public IReadOnlyList<OfficeCabinetMemberInfo> Members { get; }

        /// <summary>Verifies every folder, retaining one folder's selected payloads at a time.</summary>
        internal void ExtractSelected(IReadOnlyList<int> ordinals, long maximum, OfficeCabinetWorkBudget budget,
            Action<int, byte[]> receive, CancellationToken token) {
            var groups = new List<int>?[_folders.Count];
            long selectedBytes = 0;
            foreach (int ordinal in ordinals) {
                token.ThrowIfCancellationRequested();
                SetMember member = GetMember(ordinal);
                (groups[member.Folder] ??= new List<int>()).Add(ordinal);
                selectedBytes += member.Header.Length;
            }
            budget.Select(selectedBytes);
            for (int folder = 0; folder < _folders.Count; folder++) {
                token.ThrowIfCancellationRequested();
                List<int>? selected = groups[folder];
                var files = new FileHeader[selected?.Count ?? 0];
                for (int index = 0; index < files.Length; index++) files[index] = _files[selected![index]].Header;
                FolderData frames = _folders[folder].Open(maximum, budget, token);
                maximum -= frames.ExpandedBytes;
                byte[][] payloads = Reader.ReadFolderMembers(frames, files, token);
                for (int index = 0; index < payloads.Length; index++) receive(selected![index], payloads[index]);
            }
        }

        public byte[] ReadMember(int ordinal, long maximum, OfficeCabinetWorkBudget budget, CancellationToken token) =>
            ReadFolderMembers(new[] { ordinal }, maximum, budget, token)[0];

        public byte[][] ReadFolderMembers(IReadOnlyList<int> ordinals, long maximum,
            OfficeCabinetWorkBudget budget, CancellationToken token) {
            if (ordinals.Count == 0) return Array.Empty<byte[]>();
            var (folder, files) = GroupFiles(ordinals, token);
            return Reader.ReadFolderMembers(_folders[folder].Open(maximum, budget, token), files, token);
        }

        public void CopyFolderMembers(IReadOnlyList<int> ordinals, IReadOnlyList<Stream> staging, long maximum,
            OfficeCabinetWorkBudget budget, CancellationToken token) {
            var (folder, files) = GroupFiles(ordinals, token);
            Reader.CopyFolderMembers(_folders[folder].Open(maximum, budget, token), files, staging, token);
        }

        private (int Folder, FileHeader[] Files) GroupFiles(IReadOnlyList<int> ordinals, CancellationToken token) {
            var files = new FileHeader[ordinals.Count];
            int folder = GetMember(ordinals[0]).Folder;
            for (int index = 0; index < files.Length; index++) {
                token.ThrowIfCancellationRequested();
                SetMember member = GetMember(ordinals[index]);
                if (member.Folder != folder) throw new ArgumentException("Selected members must belong to one CAB folder.", nameof(ordinals));
                files[index] = member.Header;
            }
            return (folder, files);
        }

        public void CopyMemberTo(int ordinal, Stream staging, long maximum,
            OfficeCabinetWorkBudget budget, CancellationToken token) {
            SetMember member = GetMember(ordinal);
            FolderData frames = _folders[member.Folder].Open(maximum, budget, token);
            Reader.CopyFolderMember(frames, member.Header, staging, token);
        }

        private SetMember GetMember(int ordinal) {
            ArgumentOutOfRangeException.ThrowIfNegative(ordinal);
            ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(ordinal, Members.Count);
            return _files[ordinal];
        }

        private static void ValidateVolume(Directory current, Directory? previous, int index, int count) {
            int expectedFlags = (index == 0 ? 0 : PreviousCabinet) | (index == count - 1 ? 0 : NextCabinet);
            if (current.Volume.Index != index || (current.Volume.Flags & (PreviousCabinet | NextCabinet)) != expectedFlags ||
                previous != null && current.Volume.SetId != previous.Volume.SetId)
                throw Error("CAB_VOLUME_ORDER", "Cabinet volumes must form one complete ordered set.");
            if (previous != null && (current.Volume.HeaderReserve != previous.Volume.HeaderReserve ||
                current.Volume.FolderReserve != previous.Volume.FolderReserve || current.DataReserve != previous.DataReserve))
                throw Error("CAB_VOLUME_RESERVE", "Cabinet reserve field sizes differ within the set.");
        }

        private void ReadVolumeMembers(Directory volume, int firstFolder, List<FileHeader> preceding,
            int maxEntries, long maxExpandedBytes, ref long totalBytes, CancellationToken token) {
            int matched = 0;
            var outgoing = new HashSet<(string Name, uint Length, uint Start, uint Timestamp, ushort Attributes)>();
            var next = new List<FileHeader>();
            foreach (FileHeader file in volume.Files) {
                token.ThrowIfCancellationRequested();
                ushort role = file.FolderIndex;
                if (role == ThroughMember && volume.Folders.Length != 1)
                    throw Error("CAB_CONTINUATION", "A through-member must belong to both the first and last folder.");
                if (IsIncoming(role)) {
                    if (matched == preceding.Count || !file.HasSameContinuationIdentity(preceding[matched++]))
                        throw Error("CAB_CONTINUATION", "A repeated cabinet member does not match its original record.");
                } else {
                    if (_files.Count == maxEntries)
                        throw Error("CAB_ENTRY_COUNT_LIMIT", "The cabinet set exceeds the configured entry count.");
                    if (file.Length > maxExpandedBytes - totalBytes)
                        throw Error("CAB_EXPANDED_LIMIT", "The cabinet set's logical entries exceed the configured size limit.");
                    int localFolder = role == OutgoingMember ? volume.Folders.Length - 1 : role;
                    _files.Add(new SetMember(file, firstFolder + localFolder));
                    totalBytes += file.Length;
                }
                if (IsOutgoing(role)) {
                    if (!outgoing.Add((file.Name, file.Length, file.FolderOffset, file.Timestamp, file.Attributes)))
                        throw Error("CAB_CONTINUATION", "Multiple cabinet members have the same continuation identity.");
                    next.Add(file);
                }
            }
            if (matched != preceding.Count)
                throw Error("CAB_CONTINUATION", "The cabinet is missing a repeated member record.");
            preceding.Clear();
            preceding.AddRange(next);
        }

        private static void CheckFolderExtents(List<(int Start, int End)> extents) {
            extents.Sort((left, right) => left.Start.CompareTo(right.Start));
            int end = 0;
            foreach ((int start, int stop) in extents) {
                if (start == stop) continue;
                if (start < end) throw Error("CAB_DATA_OFFSET", "Physical cabinet folders overlap.", start);
                end = stop;
            }
        }

        private IReadOnlyList<OfficeCabinetMemberInfo> BuildInventory(CancellationToken token) {
            var entries = new List<OfficeCabinetMemberInfo>(_files.Count);
            foreach (SetMember member in _files) {
                token.ThrowIfCancellationRequested();
                SetFolder folder = _folders[member.Folder];
                FileHeader file = member.Header;
                if ((long)file.FolderOffset + file.Length > folder.ExpandedBytes)
                    throw Error("CAB_ENTRY_RANGE", "A cabinet member extends beyond its logical folder.");
                entries.Add(new OfficeCabinetMemberInfo(entries.Count, file.Name, file.Length, member.Folder,
                    folder.Compression, folder.CompressedBytes, folder.ExpandedBytes, folder.FrameCount,
                    folder.ChecksumFrames, folder.WorkBytes, folder.Unsupported, file.Timestamp));
            }
            return entries.AsReadOnly();
        }

        private static bool IsIncoming(ushort folder) => folder is IncomingMember or ThroughMember;
        private static bool IsOutgoing(ushort folder) => folder is OutgoingMember or ThroughMember;

        private readonly record struct SetMember(FileHeader Header, int Folder);
    }
}
