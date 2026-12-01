using OfficeIMO.Core.Internal;

namespace OfficeIMO.Email.Store;

internal sealed class ThunderbirdMigrationCheckpoint {
    private const int Version = 1;
    internal const string FileName = "checkpoint.bin";

    internal int FolderIndex { get; set; }
    internal int FolderItems { get; set; }
    internal int InspectedItems { get; set; }
    internal int WrittenItems { get; set; }
    internal bool HasLoss { get; set; }
    internal long JournalLength { get; set; }
    internal string JournalHash { get; set; } = string.Empty;
    internal int SkippedItems => InspectedItems - WrittenItems;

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
            InspectedItems = reader.ReadInt32(),
            WrittenItems = reader.ReadInt32(),
            HasLoss = reader.ReadBoolean(),
            JournalLength = reader.ReadInt64(),
            JournalHash = reader.ReadString()
        };
        if (stream.Position != stream.Length || state.FolderIndex < 0 ||
            state.FolderItems < 0 || state.FolderItems > state.InspectedItems ||
            state.WrittenItems < 0 || state.WrittenItems > state.InspectedItems ||
            state.JournalLength <= 0 || !ThunderbirdMigrationJournal.IsDigest(state.JournalHash)) {
            throw InvalidCheckpoint();
        }
        return state;
    }

    internal void Save(string workspace) {
        string path = Path.Combine(workspace, FileName);
        string temporary = string.Empty;
        try {
            using (FileStream stream = OfficeFileCommit.CreateTemporaryFile(path, FileOptions.None, out temporary))
            using (var writer = new BinaryWriter(stream, Encoding.UTF8, leaveOpen: true)) {
                writer.Write(Version);
                writer.Write(FolderIndex);
                writer.Write(FolderItems);
                writer.Write(InspectedItems);
                writer.Write(WrittenItems);
                writer.Write(HasLoss);
                writer.Write(JournalLength);
                writer.Write(JournalHash);
                writer.Flush();
                stream.Flush(flushToDisk: true);
            }
            OfficeFileCommit.CommitTemporaryFileAtomically(temporary, path);
            temporary = string.Empty;
        } finally {
            OfficeFileCommit.DeleteIfExists(temporary);
        }
    }

    private static InvalidDataException InvalidCheckpoint() =>
        new InvalidDataException("The Thunderbird mailbox migration checkpoint is invalid.");
}
