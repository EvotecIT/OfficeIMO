using OfficeIMO.Archives.SevenZip;

namespace OfficeIMO.Archives;

public sealed partial class ArchiveReader {
    /// <summary>The largest shared 7z folder kept decoded, twice what the writer puts into one by default.</summary>
    private const long MaximumKeptFolderBytes = 2 * SevenZipArchiveWriterOptions.DefaultSolidBlockSize;

    private HashSet<int>? _readFolders;
    private int _keptFolder = -1;
    private Dictionary<int, byte[]>? _keptContents;

    /// <summary>Returns a member of a shared 7z folder from the decoded copy this reader keeps, or null when its folder has
    /// to be decoded. The first read of a folder keeps only the requested member; a second one shows that members are read
    /// one at a time, so the folder is decoded once more in full and the reads after it cost no decoding. One folder is kept.</summary>
    private byte[]? KeptSevenZipContent(ArchiveEntry entry, CancellationToken token) {
        if (entry.FolderOrdinal is not int folder) return null;
        SevenZipFolder block = _sevenZip!.Folder(folder);
        if (folder != _keptFolder) {
            if (block.Extents.Length < 2 || block.Size > MaximumKeptFolderBytes || (_readFolders ??= new()).Add(folder)) return null;
            ForgetKeptFolder();
            var ordinals = new List<int>(block.Extents.Length) { entry.Ordinal };
            foreach (ArchiveEntry other in Entries)
                if (other.FolderOrdinal == folder && other.Ordinal != entry.Ordinal) ordinals.Add(other.Ordinal);
            _keptContents = ReadSevenZipFolder(folder, ordinals, token);
            _keptFolder = folder;
        }
        byte[] content = _keptContents![entry.Ordinal];
        // Decrypted content is cleared when it is no longer kept, so a stream that outlives the reader needs its own.
        return block.IsEncrypted ? (byte[])content.Clone() : content;
    }

    private void ForgetKeptFolder() {
        if (_keptContents != null && _sevenZip?.Folder(_keptFolder).IsEncrypted == true)
            foreach (byte[] content in _keptContents.Values) Array.Clear(content, 0, content.Length);
        _keptContents = null;
        _keptFolder = -1;
    }
}
