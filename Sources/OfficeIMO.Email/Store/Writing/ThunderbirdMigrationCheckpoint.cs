using OfficeIMO.Core.Internal;

namespace OfficeIMO.Email.Store;

internal sealed class ThunderbirdMigrationCheckpoint {
    private const int Version = 1;
    internal const string FileName = "checkpoint.bin";
    internal const string StagingFileName = "checkpoint.pending";

    internal int FolderIndex { get; set; }
    internal int FolderItems { get; set; }
    internal int ItemsScanned { get; set; }
    internal int ItemsWritten { get; set; }
    internal bool HasLoss { get; set; }
    /// <summary>Whether any loss is more than a removed transport signature. It is not stored, because the manifest says it.</summary>
    internal bool HasBlockingLoss { get; set; }
    internal long JournalLength { get; set; }
    internal string JournalHash { get; set; } = string.Empty;
    internal int ItemsSkipped => ItemsScanned - ItemsWritten;

    internal static ThunderbirdMigrationCheckpoint Read(string workspace) {
        string path = Path.Combine(workspace, FileName);
        ThunderbirdMigrationPaths.RequireFile(path);
        using var stream = File.OpenRead(path);
        if (stream.Length > 256) throw InvalidCheckpoint();
        using var reader = new BinaryReader(stream, Encoding.UTF8, leaveOpen: true);
        if (reader.ReadInt32() != Version) throw InvalidCheckpoint();
        var state = new ThunderbirdMigrationCheckpoint {
            FolderIndex = reader.ReadInt32(),
            FolderItems = reader.ReadInt32(),
            ItemsScanned = reader.ReadInt32(),
            ItemsWritten = reader.ReadInt32(),
            HasLoss = reader.ReadBoolean(),
            JournalLength = reader.ReadInt64(),
            JournalHash = reader.ReadString()
        };
        if (stream.Position != stream.Length || state.FolderIndex < 0 ||
            state.FolderItems < 0 || state.FolderItems > state.ItemsScanned ||
            state.ItemsWritten < 0 || state.ItemsWritten > state.ItemsScanned ||
            state.JournalLength <= 0 || !ThunderbirdMigrationJournal.IsDigest(state.JournalHash)) {
            throw InvalidCheckpoint();
        }
        return state;
    }

    internal void Save(string workspace) {
        string path = Path.Combine(workspace, FileName);
        string temporary = Path.Combine(workspace, StagingFileName);
        // The destination claim serializes checkpoint writes. A stopped process can
        // leave this reserved sibling behind while the last installed checkpoint is intact.
        RemovePendingFile(workspace);
        bool created = false;
        try {
            using (FileStream stream = OfficeTemporaryFile.CreateAtPath(temporary, 81920, FileOptions.None)) {
                created = true;
                using var writer = new BinaryWriter(stream, Encoding.UTF8, leaveOpen: true);
                writer.Write(Version);
                writer.Write(FolderIndex);
                writer.Write(FolderItems);
                writer.Write(ItemsScanned);
                writer.Write(ItemsWritten);
                writer.Write(HasLoss);
                writer.Write(JournalLength);
                writer.Write(JournalHash);
                writer.Flush();
                stream.Flush(flushToDisk: true);
            }
            OfficeFileCommit.CommitTemporaryFileAtomically(temporary, path);
            created = false;
        } finally {
            if (created) OfficeFileCommit.DeleteIfExists(temporary);
        }
    }

    internal static void RemovePendingFile(string workspace) {
        string path = Path.Combine(workspace, StagingFileName);
        if (!ThunderbirdMigrationPaths.Exists(path)) return;
        ThunderbirdMigrationPaths.RequireFile(path);
        File.Delete(path);
    }

    private static InvalidDataException InvalidCheckpoint() =>
        new InvalidDataException("The Thunderbird mailbox migration checkpoint is invalid.");
}
