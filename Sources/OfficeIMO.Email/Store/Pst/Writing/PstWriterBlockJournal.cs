namespace OfficeIMO.Email.Store;

/// <summary>Append-only fixed-record block index kept off the managed heap.</summary>
internal sealed class PstWriterBlockJournal : IDisposable {
    private const int RecordLength = 24;
    private const int ReferenceCountOffset = 20;
    private const string ReferenceCountMigrationSuffix = ".refcounts";
    private readonly string _referenceCountMigrationPath;
    private readonly PstWriterWorkingFile _records;
    private readonly byte[] _record = new byte[RecordLength];
    private readonly byte[] _referenceCount = new byte[sizeof(int)];
    private bool _deleteOnDispose = true;
    private bool _disposed;

    internal PstWriterBlockJournal(string path, bool resume = false, long recordCount = 0) {
        _referenceCountMigrationPath = string.Concat(path, ReferenceCountMigrationSuffix);
        _records = new PstWriterWorkingFile(path, resume);
        if (resume) {
            long length = checked(recordCount * RecordLength);
            if (_records.Length < length) throw new InvalidDataException("The PST block journal is truncated.");
            _records.SetLength(length);
        }
    }

    internal long Count => _records.Length / RecordLength;

    internal void Add(PstWriterBlock block) {
        EmailBinary.WriteUInt64(_record, 0, block.Bid);
        EmailBinary.WriteUInt64(_record, 8, unchecked((ulong)block.Offset));
        EmailBinary.WriteUInt32(_record, 16, unchecked((uint)block.Length));
        EmailBinary.WriteUInt32(_record, ReferenceCountOffset, unchecked((uint)block.ReferenceCount));
        _records.WriteRecord(_records.Length, _record);
    }

    internal void AddReference(ulong bid) => ChangeReferenceCount(bid, 1);

    /// <summary>Takes back one <see cref="AddReference"/> on a block.</summary>
    internal void RemoveReference(ulong bid) => ChangeReferenceCount(bid, -1);

    private void ChangeReferenceCount(ulong bid, int change) {
        long offset = checked(RecordIndex(bid) * RecordLength + ReferenceCountOffset);
        if (offset + sizeof(int) > _records.Length) {
            throw new InvalidDataException("The PST block reference does not identify a written block.");
        }
        _records.ReadRecord(offset, _referenceCount);
        int count = checked(EmailBinary.ReadInt32(_referenceCount, 0) + change);
        // Every written block keeps the reference it was created with.
        if (count < 1 || (change > 0 && count < 2)) {
            throw new InvalidDataException("The PST block journal contains an invalid reference count.");
        }
        EmailBinary.WriteUInt32(_referenceCount, 0, unchecked((uint)count));
        _records.WriteRecord(offset, _referenceCount);
    }

    /// <summary>Drops the records of the blocks written after the first <paramref name="recordCount"/>.</summary>
    internal void Truncate(long recordCount) {
        long length = checked(recordCount * RecordLength);
        if (length > _records.Length) throw new ArgumentOutOfRangeException(nameof(recordCount));
        _records.SetLength(length);
    }

    private static long RecordIndex(ulong bid) {
        ulong sequenceBid = bid & ~3UL;
        if (sequenceBid < 0x100 || (sequenceBid - 0x100) % 4 != 0) {
            throw new InvalidDataException("The PST block reference contains an invalid BID.");
        }
        return checked((long)((sequenceBid - 0x100) / 4));
    }

    internal bool PrepareLegacyReferenceCountMigration() {
        bool hasZero = false;
        foreach (PstWriterBlock block in ReadAll()) {
            if (block.ReferenceCount == 0) hasZero = true;
            else if (block.ReferenceCount < 0) throw new InvalidDataException(
                "The PST block journal contains a negative reference count.");
        }
        bool migrationPending = File.Exists(_referenceCountMigrationPath);
        if (!migrationPending && !hasZero) return false;
        if (!migrationPending) {
            using (var marker = new FileStream(_referenceCountMigrationPath, FileMode.CreateNew,
                FileAccess.Write, FileShare.None, 4096, FileOptions.WriteThrough)) {
                marker.WriteByte(1);
                marker.Flush(flushToDisk: true);
            }
        }
        EmailBinary.WriteUInt32(_referenceCount, 0, 1);
        for (long index = 0; index < Count; index++) {
            _records.WriteRecord(checked(index * RecordLength + ReferenceCountOffset), _referenceCount);
        }
        Flush(durable: true);
        return true;
    }

    internal void CompleteLegacyReferenceCountMigration() {
        Flush(durable: true);
        PstWriterWorkingFile.TryDelete(_referenceCountMigrationPath);
    }

    internal IEnumerable<PstWriterBlock> ReadAll() => ReadRecords(_records, Count);

    internal static IEnumerable<PstWriterBlock> ReadCheckpoint(string path, long recordCount) {
        using (var input = new FileStream(path, FileMode.Open, FileAccess.Read,
            FileShare.Read, 64 * 1024, FileOptions.SequentialScan)) {
            foreach (PstWriterBlock block in ReadRecords(input, recordCount)) yield return block;
        }
    }

    private static IEnumerable<PstWriterBlock> ReadRecords(Stream input, long recordCount) {
        if (input.Length < checked(recordCount * RecordLength)) {
            throw new InvalidDataException("The PST block journal is truncated.");
        }
        var record = new byte[RecordLength];
        for (long index = 0; index < recordCount; index++) {
            // The caller may change reference counts between two records.
            if (input.Position != index * RecordLength) input.Position = index * RecordLength;
            for (int total = 0; total < RecordLength;) {
                int read = input.Read(record, total, RecordLength - total);
                if (read == 0) throw new InvalidDataException("The PST block journal is truncated.");
                total += read;
            }
            yield return new PstWriterBlock(EmailBinary.ReadUInt64(record, 0), EmailBinary.ReadInt64(record, 8),
                EmailBinary.ReadInt32(record, 16), EmailBinary.ReadInt32(record, ReferenceCountOffset));
        }
    }

    internal void Flush(bool durable) => _records.Flush(durable);

    internal void PreserveOnDispose() {
        _deleteOnDispose = false;
        _records.PreserveOnDispose();
    }

    public void Dispose() {
        if (_disposed) return;
        _disposed = true;
        _records.Dispose();
        if (_deleteOnDispose) PstWriterWorkingFile.TryDelete(_referenceCountMigrationPath);
    }
}
