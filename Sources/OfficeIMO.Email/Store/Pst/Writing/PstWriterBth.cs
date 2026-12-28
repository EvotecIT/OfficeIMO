namespace OfficeIMO.Email.Store;

internal static class PstWriterBth {
    /// <summary>Records that fit one allocation become part of the heap as they are, so the caller can still change them.</summary>
    internal static void Complete(PstWriterHeap heap, byte[] header,
        int keySize, int valueSize, byte[] leafRecords) {
        if (leafRecords.Length > 0 && leafRecords.Length <= PstWriterHeap.MaximumAllocationBytes) {
            ArgumentNullException.ThrowIfNull(heap);
            WriteHeader(header, keySize, valueSize, 0, heap.Add(leafRecords));
            return;
        }
        using (var stream = new MemoryStream(leafRecords, writable: false)) {
            Complete(heap, header, keySize, valueSize, stream,
                leafRecords.Length / checked(keySize + valueSize));
        }
    }

    internal static void Complete(PstWriterHeap heap, byte[] header,
        int keySize, int valueSize, Stream leafRecords, long recordCount) {
        ArgumentNullException.ThrowIfNull(heap);
        if (header == null || header.Length < 8) throw new ArgumentException("A BTH header requires eight bytes.", nameof(header));
        if (leafRecords == null || !leafRecords.CanRead) {
            throw new ArgumentException("BTH leaf records require a readable stream.", nameof(leafRecords));
        }
        int recordSize = checked(keySize + valueSize);
        if (recordSize <= 0 || recordCount < 0) throw new ArgumentOutOfRangeException(nameof(recordCount));
        if (recordCount == 0) {
            WriteHeader(header, keySize, valueSize, 0, 0);
            return;
        }

        int recordsPerLeaf = Math.Max(1, PstWriterHeap.MaximumAllocationBytes / recordSize);
        var level = new List<BthReference>();
        for (long recordIndex = 0; recordIndex < recordCount; recordIndex += recordsPerLeaf) {
            int count = checked((int)Math.Min(recordsPerLeaf, recordCount - recordIndex));
            var allocation = new byte[count * recordSize];
            ReadExactly(leafRecords, allocation);
            uint hid = heap.Add(allocation);
            var firstKey = new byte[keySize];
            Buffer.BlockCopy(allocation, 0, firstKey, 0, keySize);
            level.Add(new BthReference(firstKey, hid));
        }

        int indexLevels = 0;
        int indexRecordSize = checked(keySize + 4);
        int recordsPerIndex = Math.Max(1, PstWriterHeap.MaximumAllocationBytes / indexRecordSize);
        while (level.Count > 1) {
            var parent = new List<BthReference>();
            for (int offset = 0; offset < level.Count; offset += recordsPerIndex) {
                int count = Math.Min(recordsPerIndex, level.Count - offset);
                var allocation = new byte[count * indexRecordSize];
                for (int index = 0; index < count; index++) {
                    BthReference child = level[offset + index];
                    int target = index * indexRecordSize;
                    Buffer.BlockCopy(child.FirstKey, 0, allocation, target, keySize);
                    EmailBinary.WriteUInt32(allocation, target + keySize, child.Hid);
                }
                uint hid = heap.Add(allocation);
                parent.Add(new BthReference(level[offset].FirstKey, hid));
            }
            level = parent;
            indexLevels++;
            if (indexLevels > byte.MaxValue) throw new NotSupportedException("The PST BTH is too deep.");
        }
        WriteHeader(header, keySize, valueSize, indexLevels, level[0].Hid);
    }

    private static void WriteHeader(byte[] header, int keySize, int valueSize, int indexLevels, uint rootHid) {
        header[0] = 0xB5;
        header[1] = checked((byte)keySize);
        header[2] = checked((byte)valueSize);
        header[3] = checked((byte)indexLevels);
        EmailBinary.WriteUInt32(header, 4, rootHid);
    }

    private static void ReadExactly(Stream source, byte[] buffer) {
        int total = 0;
        while (total < buffer.Length) {
            int read = source.Read(buffer, total, buffer.Length - total);
            if (read == 0) throw new EndOfStreamException("The BTH record stream ended unexpectedly.");
            total += read;
        }
    }

    private sealed class BthReference {
        internal BthReference(byte[] firstKey, uint hid) {
            FirstKey = firstKey;
            Hid = hid;
        }
        internal byte[] FirstKey { get; }
        internal uint Hid { get; }
    }
}
