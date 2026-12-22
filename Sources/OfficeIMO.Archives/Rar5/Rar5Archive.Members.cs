namespace OfficeIMO.Archives.Rar5;

internal sealed partial class Rar5Archive {
    private sealed class Member {
        internal Member(FileFields fields, FileExtras extras, string path, ArchiveEntryKind kind, int ordinal, long dictionaryLimit) {
            DictionaryLimit = dictionaryLimit;
            Fields = fields;
            Extras = extras;
            Path = path;
            Kind = kind;
            Ordinal = ordinal;
        }

        private long DictionaryLimit { get; }
        internal FileFields Fields { get; }
        internal FileExtras Extras { get; }
        internal string Path { get; }
        internal ArchiveEntryKind Kind { get; }
        internal int Ordinal { get; }
        internal bool ContinuesSolid => (Fields.Coder & 64) != 0;
        internal Member? SolidPrevious { get; set; }
        internal Member? SolidStart { get; set; }
        internal bool HasSolidDependents { get; set; }
        internal string? SolidIssue { get; set; }
        internal bool MissingSolidPredecessor { get; set; }
        internal List<Part> Parts { get; } = new();
        internal long PackedLength { get; set; }
        internal Member? CopySource { get; set; }

        internal string? CompressionUnsupportedReason {
            get {
                if (Fields.Method == 0) return null;
                if (Kind != ArchiveEntryKind.File || Extras.Redirection != null)
                    return "Compressed RAR5 links and special files are unsupported.";
                if ((Fields.Coder & 63) != 0 || (Fields.Coder >> 15) != 0)
                    return "The RAR5 compression algorithm version or compression flags are unsupported.";
                if (Fields.Method > 5)
                    return "Only RAR5 compression methods 1 through 5 are supported.";
                if (Fields.Dictionary > Rar5Decoder.MaxDictionarySize)
                    return "The RAR5 compression dictionary exceeds the supported 1 GiB profile.";
                if (Fields.Dictionary > DictionaryLimit)
                    return "The RAR5 compression dictionary exceeds MaxRar5DictionaryBytes (default 64 MiB). Raise MaxRar5DictionaryBytes and ensure MaxWindowBytes covers the declaration.";
                return SolidIssue;
            }
        }

        internal string? UnsupportedReason {
            get {
                if (CompressionUnsupportedReason is { } reason) return reason;
                if (Parts.Any(part => part.Integrity.UnknownHash)) return "The RAR5 member declares an unsupported file hash.";
                if (CopySource != null) return CopySource.Fields.Method != 0 && CopySource.ContinuesSolid
                    ? "The RAR5 file copy refers to a solid continuation."
                    : CopySource.UnsupportedReason;
                if (Kind != ArchiveEntryKind.File || Extras.Redirection != null)
                    return "The RAR5 reader cannot materialize this link or special file.";
                if (Fields.Method == 0 && Fields.Size != 0 && !Parts[Parts.Count - 1].Integrity.IsVerifiable)
                    return "The stored RAR5 member is missing a data checksum.";
                return null;
            }
        }

        internal Rar5ArchiveEntry Describe(bool passwordSupplied) =>
            new(Ordinal, Fields.Name, Path, Kind, Fields.Size, PackedLength, Fields.Method, Fields.Dictionary,
                Extras.Times, Extras.Owner, Extras.Redirection, UnsupportedReason == null && (Extras.Encryption == null || passwordSupplied));
    }

    private readonly struct Part {
        internal Part(Stream source, int volume, long offset, long length, Integrity integrity, bool keyedChecksum) {
            Source = source;
            Volume = volume;
            Offset = offset;
            Length = length;
            Integrity = integrity;
            KeyedChecksum = keyedChecksum;
        }
        internal Stream Source { get; }
        internal int Volume { get; }
        internal long Offset { get; }
        internal long Length { get; }
        internal Integrity Integrity { get; }
        internal bool KeyedChecksum { get; }
    }

    private readonly struct Integrity {
        internal Integrity(uint? crc, byte[]? hash, bool unknownHash) {
            Crc = crc;
            Hash = hash;
            UnknownHash = unknownHash;
        }
        internal uint? Crc { get; }
        internal byte[]? Hash { get; }
        internal bool UnknownHash { get; }
        internal bool IsVerifiable => Crc.HasValue || Hash != null;
    }

    private static Member CreateMember(FileFields fields, FileExtras extras, int ordinal, ArchivePaths? paths,
        ArchiveLimits limits, ArchiveBlockBudget budget) {
        if (fields.Name.IndexOf('\\') >= 0 || fields.Name.IndexOf('\ufffe') >= 0)
            throw ArchiveCorruption.Create("The RAR5 member name is not portable: " + fields.Name);
        ArchiveEntryKind kind = extras.Redirection?.Kind switch {
            Rar5RedirectionKind.UnixSymbolicLink or Rar5RedirectionKind.WindowsSymbolicLink => ArchiveEntryKind.SymbolicLink,
            Rar5RedirectionKind.HardLink => ArchiveEntryKind.HardLink,
            Rar5RedirectionKind.FileCopy => ArchiveEntryKind.File,
            not null => ArchiveEntryKind.Special,
            _ => GetKind(fields.Host, fields.Attributes, (fields.Flags & 1) != 0)
        };
        if (!limits.DeferRar5EntrySizeLimitUntilRead) limits.CheckEntry(fields.Size);
        ChargePathWork(fields.Name, kind == ArchiveEntryKind.Directory, budget);
        string path = paths == null ? fields.Name
            : kind == ArchiveEntryKind.Directory ? paths.AddDirectory(fields.Name) : paths.Add(fields.Name);
        return new Member(fields, extras, path, kind, ordinal, limits.Rar5Dictionary);
    }

    private static void ChargePathWork(string name, bool directory, ArchiveBlockBudget budget) {
        long characters = directory ? 2L * name.Length : name.Length;
        for (int i = 0; i < name.Length; i++) {
            if (name[i] == '/') characters += i;
        }
        budget.Charge(0, 4 * characters);
    }

    private static ArchiveEntryKind GetKind(ulong host, ulong attributes, bool directory) {
        if (host == 1) {
            ulong mode = attributes & 0xf000;
            if (mode == 0xa000) return ArchiveEntryKind.SymbolicLink;
            if (mode is not (0 or 0x4000 or 0x8000)) return ArchiveEntryKind.Special;
            if (mode != 0 && directory != (mode == 0x4000))
                throw ArchiveCorruption.Create("The RAR5 directory flag disagrees with the Unix file type.");
        } else if (host != 0 || (attributes & 0x400) != 0) {
            return ArchiveEntryKind.Special;
        }
        return directory ? ArchiveEntryKind.Directory : ArchiveEntryKind.File;
    }
}
