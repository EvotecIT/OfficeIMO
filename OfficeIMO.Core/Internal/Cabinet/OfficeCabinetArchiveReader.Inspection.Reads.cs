namespace OfficeIMO.Core.Internal.Cabinet;

internal static partial class OfficeCabinetArchiveReader {
    internal sealed partial class Inspection {
        /// <summary>Writes a selected range to caller-owned private staging while verifying its complete folder.
        /// Bytes written before a later failure are unverified; callers must discard staging on every failure.</summary>
        internal void CopyMemberTo(int ordinal, Stream staging, long maxExpandedBytes,
            OfficeCabinetWorkBudget workBudget, CancellationToken token) {
            ArgumentOutOfRangeException.ThrowIfNegative(ordinal);
            ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(ordinal, Members.Count);
            var reader = new Reader(_data, maxExpandedBytes, _maxEntryBytes, _maxEntries, token, workBudget);
            reader._length = _directory.Length;
            var file = _directory.Files[ordinal];
            reader.CopyFolderMember(_directory.Folders[file.FolderIndex], _directory.DataReserve, file, staging, maxExpandedBytes);
            token.ThrowIfCancellationRequested();
        }

        /// <summary>Decodes one complete folder by frames, retaining only selected complete members in request order.</summary>
        internal byte[][] ReadFolderMembers(IReadOnlyList<int> ordinals, long maxExpandedBytes,
            OfficeCabinetWorkBudget workBudget, CancellationToken token) {
            if (ordinals.Count == 0) return Array.Empty<byte[]>();
            var (folder, files) = GroupFiles(ordinals, token);
            return CreateReader(maxExpandedBytes, workBudget, token)
                .ReadFolderMembers(folder, _directory.DataReserve, files, maxExpandedBytes);
        }

        /// <summary>Copies ranges of a single verified folder to private staging, including overlapping members.</summary>
        internal void CopyFolderMembers(IReadOnlyList<int> ordinals, IReadOnlyList<Stream> staging, long maxExpandedBytes,
            OfficeCabinetWorkBudget workBudget, CancellationToken token) {
            var (folder, files) = GroupFiles(ordinals, token);
            CreateReader(maxExpandedBytes, workBudget, token)
                .CopyFolderMembers(folder, _directory.DataReserve, files, staging, maxExpandedBytes);
        }

        private (FolderHeader Folder, FileHeader[] Files) GroupFiles(IReadOnlyList<int> ordinals, CancellationToken token) {
            int folderIndex = -1;
            var files = new FileHeader[ordinals.Count];
            for (int index = 0; index < ordinals.Count; index++) {
                token.ThrowIfCancellationRequested();
                int ordinal = ordinals[index];
                if (ordinal < 0 || ordinal >= Members.Count) throw new ArgumentOutOfRangeException(nameof(ordinals));
                FileHeader file = _directory.Files[ordinal];
                int currentFolder = file.FolderIndex;
                if (folderIndex >= 0 && currentFolder != folderIndex)
                    throw new ArgumentException("Selected members must belong to one CAB folder.", nameof(ordinals));
                folderIndex = currentFolder;
                files[index] = file;
            }
            return (_directory.Folders[folderIndex], files);
        }

        private Reader CreateReader(long maxExpandedBytes, OfficeCabinetWorkBudget workBudget, CancellationToken token) =>
            new Reader(_data, maxExpandedBytes, _maxEntryBytes, _maxEntries, token, workBudget) { _length = _directory.Length };
    }
}
