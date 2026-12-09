namespace OfficeIMO.Archives;

/// <summary>Where <see cref="ArchiveReader.ReadMembers"/> holds the members it returns.</summary>
public enum ArchiveMemberStorage {
    /// <summary>In memory. Suited to small selections.</summary>
    Memory,
    /// <summary>In one private temporary file deleted when the batch is disposed. Suited to large members.</summary>
    TemporaryFile
}
