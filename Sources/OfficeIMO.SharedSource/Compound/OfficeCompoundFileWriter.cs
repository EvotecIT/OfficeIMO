using System.Buffers;
using System.Text;

namespace OfficeIMO.Core.Internal {
    /// <summary>
    /// Writes simple OLE compound document containers used by legacy Office binary formats.
    /// </summary>
    internal static class OfficeCompoundFileWriter {
        private const int SectorSize = 512;
        private const int MiniSectorSize = 64;
        private const int MiniStreamCutoffSize = 4096;
        private const uint FreeSect = 0xffffffff;
        private const uint EndOfChain = 0xfffffffe;
        private const uint FatSect = 0xfffffffd;
        private const uint DifSect = 0xfffffffc;
        private static readonly byte[] Zeros = new byte[SectorSize];
        private static readonly byte[] Signature = { 0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1 };
        // This writer emits only version 3 files (512-byte sectors), including rewrites of version 4 sources. Version 3
        // caps each stream, including the mini stream, at 0x80000000 bytes; only version 4 (4096-byte sectors) allows
        // larger streams, so every stream written here is held to the version 3 limit.
        internal const long MaximumVersion3StreamLength = 0x80000000L;

        internal static byte[] Write(IReadOnlyList<OfficeCompoundStream> streams, Guid? rootClassId = null) {
            ArgumentNullException.ThrowIfNull(streams);
            if (streams.Count == 0) throw new ArgumentException("At least one compound stream is required.", nameof(streams));

            return Write(OfficeCompoundWriterLayout.Create(streams), rootClassId);
        }

        /// <summary>Writes a prepared layout into one byte array.</summary>
        internal static byte[] Write(OfficeCompoundWriterLayout layout, Guid? rootClassId = null) {
            ArgumentNullException.ThrowIfNull(layout);
            using (var output = CreateExactOutput(layout)) {
                Write(output, layout, rootClassId);
                return GetExactOutputBuffer(output);
            }
        }

        internal static void Write(Stream output, IReadOnlyList<OfficeCompoundStream> streams,
            Guid? rootClassId = null, CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            ArgumentNullException.ThrowIfNull(output);
            if (!output.CanWrite) throw new ArgumentException("The compound output must be writable.", nameof(output));
            ArgumentNullException.ThrowIfNull(streams);
            if (streams.Count == 0) throw new ArgumentException("At least one compound stream is required.", nameof(streams));
            Write(output, OfficeCompoundWriterLayout.Create(streams), rootClassId, cancellationToken);
        }

        /// <summary>Rewrites selected streams while retaining the source directory hierarchy and metadata.</summary>
        internal static byte[] Rewrite(OfficeCompoundFile source,
            IReadOnlyDictionary<string, byte[]> replacementStreams,
            IReadOnlyCollection<string>? removedPaths = null, long maxOutputBytes = int.MaxValue,
            System.Threading.CancellationToken cancellationToken = default) {
            OfficeCompoundWriterLayout layout = PrepareRewrite(source, replacementStreams, removedPaths, maxOutputBytes, cancellationToken);
            using (var output = CreateExactOutput(layout)) {
                Write(output, layout, source.RootEntry.ClassId == Guid.Empty ? null : source.RootEntry.ClassId, cancellationToken);
                cancellationToken.ThrowIfCancellationRequested();
                return GetExactOutputBuffer(output);
            }
        }

        /// <summary>Measures the same bounded rewrite layout without materializing its output bytes.</summary>
        internal static long GetRewriteLength(OfficeCompoundFile source,
            IReadOnlyDictionary<string, byte[]> replacementStreams,
            IReadOnlyCollection<string>? removedPaths = null, long maxOutputBytes = int.MaxValue,
            CancellationToken cancellationToken = default) =>
            GetSerializedLength(PrepareRewrite(source, replacementStreams, removedPaths, maxOutputBytes, cancellationToken));

        private static OfficeCompoundWriterLayout PrepareRewrite(OfficeCompoundFile source,
            IReadOnlyDictionary<string, byte[]> replacementStreams, IReadOnlyCollection<string>? removedPaths,
            long maxOutputBytes, CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            if (maxOutputBytes < 1) throw new ArgumentOutOfRangeException(nameof(maxOutputBytes));
            ArgumentNullException.ThrowIfNull(source);
            ArgumentNullException.ThrowIfNull(replacementStreams);
            var removals = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (removedPaths != null) {
                foreach (string path in removedPaths) {
                    if (path == null) throw new ArgumentException("Removed compound paths cannot be null.", nameof(removedPaths));
                    string normalized = NormalizePath(path);
                    if (normalized.Length == 0) {
                        throw new ArgumentException("The compound root cannot be removed.", nameof(removedPaths));
                    }
                    removals.Add(normalized);
                }
            }
            var replacements = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
            foreach (KeyValuePair<string, byte[]> replacement in replacementStreams) {
                string normalized = NormalizePath(replacement.Key);
                if (IsRemoved(normalized, removals)) {
                    throw new ArgumentException(
                        $"Replacement stream '{normalized}' is inside a removed compound path.",
                        nameof(replacementStreams));
                }
                replacements[normalized] = replacement.Value
                    ?? throw new ArgumentException("Replacement stream bytes cannot be null.", nameof(replacementStreams));
            }

            var streams = new List<OfficeCompoundStream>();
            var retainedPaths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (OfficeCompoundFileEntry entry in source.Entries.Where(entry => entry.IsStream && !entry.IsFallback)) {
                cancellationToken.ThrowIfCancellationRequested();
                if (IsRemoved(entry.Path, removals)) continue;
                byte[] bytes = replacements.TryGetValue(entry.Path, out byte[]? replacement)
                    ? replacement
                    : source.Streams[entry.Path];
                streams.Add(new OfficeCompoundStream(entry.Path, bytes));
                retainedPaths.Add(entry.Path);
            }
            foreach (KeyValuePair<string, byte[]> replacement in replacements) {
                if (retainedPaths.Add(replacement.Key)) {
                    streams.Add(new OfficeCompoundStream(replacement.Key, replacement.Value));
                }
            }
            if (streams.Count == 0) {
                throw new ArgumentException("At least one compound stream is required.", nameof(source));
            }
            OfficeCompoundWriterLayout layout = OfficeCompoundWriterLayout.Create(streams, source, removals);
            if (GetSerializedLength(layout) > maxOutputBytes) throw OfficeOutputLimit.Create("Compound output exceeds the configured byte limit.");
            cancellationToken.ThrowIfCancellationRequested();
            return layout;
        }

        private static string NormalizePath(string path) =>
            path.Replace('\\', '/').Trim('/');

        private static bool IsRemoved(string path, IReadOnlyCollection<string> removals) {
            foreach (string removal in removals) {
                if (string.Equals(path, removal, StringComparison.OrdinalIgnoreCase)
                    || path.StartsWith(removal + "/", StringComparison.OrdinalIgnoreCase)) {
                    return true;
                }
            }
            return false;
        }

        /// <summary>Writes a layout prepared before the caller mutates its destination.</summary>
        internal static void Write(Stream output, OfficeCompoundWriterLayout directoryLayout, Guid? rootClassId, CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            var streams = new List<OfficeCompoundWriterEntry>(directoryLayout.Streams.Count);
            directoryLayout.VisitStreamsByPath(entry => {
                CountSectors(entry);
                streams.Add(entry);
            });

            using MiniStreamLayout miniStreamLayout = MiniStreamLayout.Create(streams, cancellationToken);
            int regularStreamSectorCount = 0;
            foreach (OfficeCompoundWriterEntry stream in streams) {
                cancellationToken.ThrowIfCancellationRequested();
                if (stream.IsMiniStream) {
                    continue;
                }

                stream.StartSector = unchecked((uint)regularStreamSectorCount);
                regularStreamSectorCount = checked(regularStreamSectorCount + stream.SectorCount);
            }

            uint miniStreamStartSector = EndOfChain;
            if (miniStreamLayout.StreamByteLength > 0) {
                miniStreamStartSector = unchecked((uint)regularStreamSectorCount);
                regularStreamSectorCount = checked(regularStreamSectorCount +
                    miniStreamLayout.StreamByteLength / SectorSize);
            }

            int directorySectorCount = CalculateDirectorySectorCount(directoryLayout.Entries.Count);
            int miniFatSectorCount = miniStreamLayout.FatBytes.Length / SectorSize;
            int sectorCountBeforeFat = regularStreamSectorCount + directorySectorCount + miniFatSectorCount;
            CalculateAllocationTableSectorCounts(sectorCountBeforeFat, out int fatSectorCount, out int difatSectorCount);

            int directorySector = regularStreamSectorCount;
            uint miniFatStartSector = miniFatSectorCount == 0
                ? EndOfChain
                : unchecked((uint)(directorySector + directorySectorCount));
            int firstFatSector = directorySector + directorySectorCount;
            if (miniFatSectorCount > 0) {
                firstFatSector += miniFatSectorCount;
            }
            int firstDifatSector = firstFatSector + fatSectorCount;

            byte[] directory = BuildDirectory(directoryLayout, directorySectorCount,
                miniStreamStartSector, miniStreamLayout.StreamLength, rootClassId);
            byte[] fat = BuildFat(
                streams,
                miniStreamStartSector,
                miniStreamLayout.StreamByteLength / SectorSize,
                directorySector,
                directorySectorCount,
                miniFatStartSector,
                miniFatSectorCount,
                firstFatSector,
                fatSectorCount,
                firstDifatSector,
                difatSectorCount);
            byte[] difat = BuildDifat(firstFatSector, fatSectorCount, firstDifatSector, difatSectorCount);

            output.Write(BuildHeader(directorySector, firstFatSector, fatSectorCount, miniFatStartSector,
                miniFatSectorCount, firstDifatSector, difatSectorCount), 0, SectorSize);
            foreach (OfficeCompoundWriterEntry stream in streams) {
                if (!stream.IsMiniStream) {
                    WritePaddedStream(output, stream, SectorSize, cancellationToken);
                }
            }

            miniStreamLayout.WriteTo(output, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();

            output.Write(directory, 0, directory.Length);
            if (miniStreamLayout.FatBytes.Length > 0) {
                output.Write(miniStreamLayout.FatBytes, 0, miniStreamLayout.FatBytes.Length);
            }

            output.Write(fat, 0, fat.Length);
            if (difat.Length > 0) output.Write(difat, 0, difat.Length);
        }

        internal static long GetSerializedLength(IReadOnlyList<OfficeCompoundStream> streams) {
            ArgumentNullException.ThrowIfNull(streams);
            if (streams.Count == 0) throw new ArgumentException("At least one compound stream is required.", nameof(streams));

            return GetSerializedLength(OfficeCompoundWriterLayout.Create(streams));
        }

        /// <summary>Measures a prepared layout without rebuilding its directory or serializing its streams.</summary>
        internal static long GetSerializedLength(OfficeCompoundWriterLayout layout) {
            int regularStreamSectorCount = 0;
            int miniSectorCount = 0;
            foreach (OfficeCompoundWriterEntry stream in layout.Streams) {
                long length = stream.Stream?.Length ?? 0;
                if (length > MaximumVersion3StreamLength) ThrowStreamTooLarge();
                if (length == 0) continue;
                if (length < MiniStreamCutoffSize) {
                    miniSectorCount = checked(miniSectorCount + (int)((length + MiniSectorSize - 1) / MiniSectorSize));
                } else {
                    regularStreamSectorCount = checked(regularStreamSectorCount +
                        (int)((length + SectorSize - 1) / SectorSize));
                }
            }

            int miniStreamSectorCount = checked(((miniSectorCount * MiniSectorSize) + SectorSize - 1) / SectorSize);
            int directorySectorCount = CalculateDirectorySectorCount(layout.Entries.Count);
            int miniFatSectorCount = checked(((miniSectorCount * 4) + SectorSize - 1) / SectorSize);
            int sectorCountBeforeFat = checked(regularStreamSectorCount + miniStreamSectorCount +
                directorySectorCount + miniFatSectorCount);
            CalculateAllocationTableSectorCounts(sectorCountBeforeFat, out int fatSectorCount,
                out int difatSectorCount);
            return checked((1L + sectorCountBeforeFat + fatSectorCount + difatSectorCount) * SectorSize);
        }

        private static MemoryStream CreateExactOutput(OfficeCompoundWriterLayout layout) {
            long serializedLength = GetSerializedLength(layout);
            if (serializedLength > int.MaxValue) {
                throw new NotSupportedException(
                    "A compound file returned as a byte array cannot exceed 2 GiB.");
            }

            return new MemoryStream(checked((int)serializedLength));
        }

        private static byte[] GetExactOutputBuffer(MemoryStream output) {
            if (output.Length != output.Capacity) {
                throw new InvalidDataException(
                    "The compound writer did not produce its planned serialized length.");
            }

            return output.GetBuffer();
        }

        private static int CalculateDirectorySectorCount(int directoryEntryCount) {
            return Math.Max(1, (checked(directoryEntryCount * 128) + SectorSize - 1) / SectorSize);
        }

        private static void CalculateAllocationTableSectorCounts(int sectorCountBeforeFat,
            out int fatSectorCount, out int difatSectorCount) {
            fatSectorCount = 1;
            difatSectorCount = 0;
            while (true) {
                int totalSectors = checked(sectorCountBeforeFat + fatSectorCount + difatSectorCount);
                int requiredFatSectors = (totalSectors + 127) / 128;
                int requiredDifatSectors = requiredFatSectors <= 109 ? 0 : (requiredFatSectors - 109 + 126) / 127;
                if (requiredFatSectors == fatSectorCount && requiredDifatSectors == difatSectorCount) return;
                fatSectorCount = requiredFatSectors;
                difatSectorCount = requiredDifatSectors;
            }
        }

        private static byte[] BuildHeader(int directorySector, int firstFatSector, int fatSectorCount,
            uint miniFatStartSector, int miniFatSectorCount, int firstDifatSector, int difatSectorCount) {
            byte[] header = new byte[SectorSize];
            Buffer.BlockCopy(Signature, 0, header, 0, Signature.Length);
            WriteUInt16(header, 24, 0x003e);
            WriteUInt16(header, 26, 0x0003);
            WriteUInt16(header, 28, 0xfffe);
            WriteUInt16(header, 30, 0x0009);
            WriteUInt16(header, 32, 0x0006);
            WriteUInt32(header, 44, unchecked((uint)fatSectorCount));
            WriteUInt32(header, 48, unchecked((uint)directorySector));
            WriteUInt32(header, 56, MiniStreamCutoffSize);
            WriteUInt32(header, 60, miniFatStartSector);
            WriteUInt32(header, 64, unchecked((uint)miniFatSectorCount));
            WriteUInt32(header, 68, difatSectorCount == 0 ? EndOfChain : unchecked((uint)firstDifatSector));
            WriteUInt32(header, 72, unchecked((uint)difatSectorCount));

            for (int i = 0; i < 109; i++) {
                uint value = i < fatSectorCount ? unchecked((uint)(firstFatSector + i)) : FreeSect;
                WriteUInt32(header, 76 + i * 4, value);
            }

            return header;
        }

        private static byte[] BuildDirectory(OfficeCompoundWriterLayout layout, int directorySectorCount,
            uint miniStreamStartSector, int miniStreamLength, Guid? rootClassId) {
            byte[] directory = new byte[checked(directorySectorCount * SectorSize)];
            foreach (OfficeCompoundWriterEntry entry in layout.Entries) {
                uint startSector = EndOfChain;
                ulong size = 0;
                if (entry.ObjectType == 5) {
                    startSector = miniStreamStartSector;
                    size = unchecked((ulong)miniStreamLength);
                } else if (entry.ObjectType == 2) {
                    startSector = entry.StartSector;
                    size = unchecked((ulong)entry.Stream!.Length);
                }
                WriteDirectoryEntry(
                    directory,
                    checked(entry.DirectoryIndex * 128),
                    entry.Name,
                    entry.ObjectType,
                    entry.LeftSiblingId,
                    entry.RightSiblingId,
                    entry.ChildId,
                    startSector,
                    size,
                    entry.ObjectType == 5 ? rootClassId ?? entry.ClassId : entry.ClassId,
                    entry.StateBits,
                    entry.CreationTime,
                    entry.ModifiedTime);
            }

            return directory;
        }

        private static byte[] BuildFat(
            List<OfficeCompoundWriterEntry> streams,
            uint miniStreamStartSector,
            int miniStreamSectorCount,
            int directorySector,
            int directorySectorCount,
            uint miniFatStartSector,
            int miniFatSectorCount,
            int firstFatSector,
            int fatSectorCount,
            int firstDifatSector,
            int difatSectorCount) {
            byte[] fat = new byte[checked(fatSectorCount * SectorSize)];
            for (int offset = 0; offset < fat.Length; offset += 4) {
                WriteUInt32(fat, offset, FreeSect);
            }

            foreach (OfficeCompoundWriterEntry stream in streams) {
                if (!stream.IsMiniStream) {
                    WriteFatChain(fat, stream.StartSector, stream.SectorCount);
                }
            }

            if (miniStreamSectorCount > 0) {
                WriteFatChain(fat, miniStreamStartSector, miniStreamSectorCount);
            }

            WriteFatChain(fat, unchecked((uint)directorySector), directorySectorCount);
            if (miniFatSectorCount > 0) {
                WriteFatChain(fat, miniFatStartSector, miniFatSectorCount);
            }

            for (int i = 0; i < fatSectorCount; i++) {
                WriteFatEntry(fat, firstFatSector + i, FatSect);
            }
            for (int i = 0; i < difatSectorCount; i++) {
                WriteFatEntry(fat, firstDifatSector + i, DifSect);
            }

            return fat;
        }

        private static byte[] BuildDifat(int firstFatSector, int fatSectorCount, int firstDifatSector,
            int difatSectorCount) {
            if (difatSectorCount == 0) return Array.Empty<byte>();
            byte[] difat = new byte[checked(difatSectorCount * SectorSize)];
            for (int offset = 0; offset < difat.Length; offset += 4) WriteUInt32(difat, offset, FreeSect);
            int fatIndex = 109;
            for (int sectorIndex = 0; sectorIndex < difatSectorCount; sectorIndex++) {
                int offset = sectorIndex * SectorSize;
                for (int entryIndex = 0; entryIndex < 127 && fatIndex < fatSectorCount; entryIndex++, fatIndex++) {
                    WriteUInt32(difat, offset + entryIndex * 4, unchecked((uint)(firstFatSector + fatIndex)));
                }
                uint next = sectorIndex + 1 == difatSectorCount
                    ? EndOfChain
                    : unchecked((uint)(firstDifatSector + sectorIndex + 1));
                WriteUInt32(difat, offset + 127 * 4, next);
            }
            return difat;
        }

        private static void WriteFatChain(byte[] fat, uint firstSector, int sectorCount) {
            if (sectorCount == 0 || firstSector == EndOfChain) {
                return;
            }

            for (int i = 0; i < sectorCount; i++) {
                bool lastSector = i + 1 == sectorCount;
                uint sector = unchecked(firstSector + (uint)i);
                WriteFatEntry(fat, checked((int)sector), lastSector ? EndOfChain : unchecked(sector + 1));
            }
        }

        private static void WriteDirectoryEntry(byte[] buffer, int offset, string name, byte type, uint left, uint right,
            uint child, uint startSector, ulong size, Guid? classId, uint stateBits, ulong creationTime,
            ulong modifiedTime) {
            // The terminator is already zero.
            int nameLength = Encoding.Unicode.GetBytes(name, 0, name.Length, buffer, offset);
            WriteUInt16(buffer, offset + 64, checked((ushort)(nameLength + 2)));
            buffer[offset + 66] = type;
            buffer[offset + 67] = 1;
            WriteUInt32(buffer, offset + 68, left);
            WriteUInt32(buffer, offset + 72, right);
            WriteUInt32(buffer, offset + 76, child);
            if (classId.GetValueOrDefault() != Guid.Empty) {
                byte[] classIdBytes = classId.GetValueOrDefault().ToByteArray();
                Buffer.BlockCopy(classIdBytes, 0, buffer, offset + 80, classIdBytes.Length);
            }
            WriteUInt32(buffer, offset + 96, stateBits);
            WriteUInt64(buffer, offset + 100, creationTime);
            WriteUInt64(buffer, offset + 108, modifiedTime);
            WriteUInt32(buffer, offset + 116, startSector);
            WriteUInt64(buffer, offset + 120, size);
        }

        private static void WriteUInt16(byte[] buffer, int offset, ushort value) {
            buffer[offset] = (byte)(value & 0xff);
            buffer[offset + 1] = (byte)((value >> 8) & 0xff);
        }

        private static void WriteUInt32(byte[] buffer, int offset, uint value) {
            buffer[offset] = (byte)(value & 0xff);
            buffer[offset + 1] = (byte)((value >> 8) & 0xff);
            buffer[offset + 2] = (byte)((value >> 16) & 0xff);
            buffer[offset + 3] = (byte)((value >> 24) & 0xff);
        }

        private static void WriteUInt64(byte[] buffer, int offset, ulong value) {
            WriteUInt32(buffer, offset, unchecked((uint)(value & 0xffffffffUL)));
            WriteUInt32(buffer, offset + 4, unchecked((uint)(value >> 32)));
        }

        private static void WriteFatEntry(byte[] fat, int sector, uint value) {
            WriteUInt32(fat, checked(sector * 4), value);
        }

        private static void ThrowStreamTooLarge() =>
            throw new NotSupportedException("A version 3 compound stream cannot exceed 2 GiB.");

        /// <summary>Counts the sectors of a stream before any of them is placed.</summary>
        private static void CountSectors(OfficeCompoundWriterEntry entry) {
            long length = (entry.Stream ?? throw new InvalidDataException("A compound stream has no payload.")).Length;
            if (length < 0) throw new InvalidDataException("A compound stream has a negative length.");
            if (length > MaximumVersion3StreamLength) ThrowStreamTooLarge();
            entry.IsMiniStream = length < MiniStreamCutoffSize;
            int unit = entry.IsMiniStream ? MiniSectorSize : SectorSize;
            entry.SectorCount = checked((int)((length + unit - 1) / unit));
            entry.StartSector = EndOfChain;
        }

        private static void WritePaddedStream(Stream output, OfficeCompoundWriterEntry entry, int unitSize, CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            OfficeCompoundStream payload = entry.Stream!;
            if (payload.TryGetBuffer(out byte[]? bytes, out int offset, out int count)) {
                while (count > 0) {
                    cancellationToken.ThrowIfCancellationRequested();
                    int chunk = Math.Min(count, 81920); output.Write(bytes!, offset, chunk); offset += chunk; count -= chunk;
                }
            } else if (payload.Segments is IReadOnlyList<ArraySegment<byte>> segments) {
                foreach (ArraySegment<byte> segment in segments) {
                    cancellationToken.ThrowIfCancellationRequested();
                    output.Write(segment.Array!, segment.Offset, segment.Count);
                }
            } else {
                using Stream input = payload.OpenRead();
                CopyExact(input, output, payload.Length, cancellationToken);
                if (input.ReadByte() >= 0) throw new InvalidDataException("A compound stream exceeds its declared length.");
            }
            long paddedLength = checked((long)entry.SectorCount * unitSize);
            WriteZeros(output, paddedLength - payload.Length);
        }

        private static void CopyExact(Stream input, Stream output, long length, CancellationToken cancellationToken) {
            var buffer = new byte[(int)Math.Min(81920, Math.Max(1, length))];
            long remaining = length;
            while (remaining > 0) {
                cancellationToken.ThrowIfCancellationRequested();
                int read = input.Read(buffer, 0, (int)Math.Min(buffer.Length, remaining));
                if (read == 0) throw new EndOfStreamException("A compound stream ended before its declared length.");
                output.Write(buffer, 0, read);
                remaining -= read;
            }
        }

        private static void WriteZeros(Stream output, long count) {
            if (count <= 0) return;
            while (count > 0) {
                int write = (int)Math.Min(Zeros.Length, count);
                output.Write(Zeros, 0, write);
                count -= write;
            }
        }

        private sealed class MiniStreamLayout : IDisposable {
            private MiniStreamLayout(string? streamPath, int streamByteLength, byte[] fatBytes, int streamLength,
                List<OfficeCompoundWriterEntry>? memoryStreams = null) {
                StreamPath = streamPath;
                StreamByteLength = streamByteLength;
                FatBytes = fatBytes;
                StreamLength = streamLength;
                _memoryStreams = memoryStreams;
            }

            private readonly List<OfficeCompoundWriterEntry>? _memoryStreams;

            internal string? StreamPath { get; }

            internal int StreamByteLength { get; }

            internal byte[] FatBytes { get; }

            internal int StreamLength { get; }

            internal static MiniStreamLayout Create(List<OfficeCompoundWriterEntry> streams, CancellationToken cancellationToken) {
                var miniStreams = new List<OfficeCompoundWriterEntry>(streams.Count);
                int miniSectorCount = 0;
                bool inMemory = true;
                foreach (OfficeCompoundWriterEntry stream in streams) {
                    if (!stream.IsMiniStream || stream.SectorCount == 0) continue;
                    miniStreams.Add(stream);
                    stream.StartSector = unchecked((uint)miniSectorCount);
                    miniSectorCount = checked(miniSectorCount + stream.SectorCount);
                    inMemory &= stream.Stream!.TryGetBuffer(out _, out _, out _);
                }
                if (miniStreams.Count == 0) {
                    return new MiniStreamLayout(null, 0, Array.Empty<byte>(), 0);
                }

                byte[] miniFat = new byte[(((miniSectorCount * 4) + SectorSize - 1) / SectorSize) * SectorSize];
                for (int offset = 0; offset < miniFat.Length; offset += 4) {
                    WriteUInt32(miniFat, offset, FreeSect);
                }
                foreach (OfficeCompoundWriterEntry stream in miniStreams) {
                    for (int i = 0; i < stream.SectorCount; i++) {
                        bool lastSector = i + 1 == stream.SectorCount;
                        uint sector = unchecked(stream.StartSector + (uint)i);
                        WriteUInt32(miniFat, checked((int)sector * 4), lastSector ? EndOfChain : unchecked(sector + 1));
                    }
                }

                int streamLength = checked(miniSectorCount * MiniSectorSize);
                int byteLength = checked((streamLength + SectorSize - 1) / SectorSize * SectorSize);
                // Already-owned byte arrays need no disk staging or second aggregate buffer.
                if (inMemory) {
                    return new MiniStreamLayout(null, byteLength, miniFat, streamLength, miniStreams);
                }

                string path = Path.Combine(Path.GetTempPath(),
                    string.Concat("OfficeIMO.Cfb.", Guid.NewGuid().ToString("N"), ".mini"));
                try {
                    using (var miniStream = new FileStream(path, FileMode.CreateNew, FileAccess.Write,
                               FileShare.Read, 81920, FileOptions.SequentialScan)) {
                        foreach (OfficeCompoundWriterEntry stream in miniStreams) {
                            WritePaddedStream(miniStream, stream, MiniSectorSize, cancellationToken);
                        }
                        WriteZeros(miniStream, byteLength - miniStream.Position);
                    }
                    return new MiniStreamLayout(path, byteLength, miniFat, streamLength);
                } catch {
                    if (File.Exists(path)) File.Delete(path);
                    throw;
                }
            }

            internal void WriteTo(Stream output, CancellationToken cancellationToken) {
                if (_memoryStreams != null) {
                    WriteMemoryStreams(output, _memoryStreams, cancellationToken);
                    return;
                }
                if (StreamPath == null) return;
                using (var input = new FileStream(StreamPath, FileMode.Open, FileAccess.Read,
                           FileShare.Read, 81920, FileOptions.SequentialScan)) {
                    CopyExact(input, output, StreamByteLength, cancellationToken);
                }
            }

            // Most of these streams hold a few bytes, so they go to the output in larger pieces.
            private void WriteMemoryStreams(Stream output, List<OfficeCompoundWriterEntry> streams, CancellationToken cancellationToken) {
                byte[] buffer = ArrayPool<byte>.Shared.Rent(Math.Min(StreamByteLength, 81920));
                try {
                    int used = 0;
                    foreach (OfficeCompoundWriterEntry stream in streams) {
                        cancellationToken.ThrowIfCancellationRequested();
                        stream.Stream!.TryGetBuffer(out byte[]? bytes, out int offset, out int count);
                        // A mini stream is shorter than the cutoff, so it always fits an empty buffer.
                        int paddedLength = stream.SectorCount * MiniSectorSize;
                        if (paddedLength > buffer.Length - used) {
                            output.Write(buffer, 0, used);
                            used = 0;
                        }
                        Buffer.BlockCopy(bytes!, offset, buffer, used, count);
                        Array.Clear(buffer, used + count, paddedLength - count);
                        used += paddedLength;
                    }
                    output.Write(buffer, 0, used);
                } finally {
                    ArrayPool<byte>.Shared.Return(buffer);
                }
                WriteZeros(output, StreamByteLength - StreamLength);
            }

            public void Dispose() {
                if (StreamPath != null && File.Exists(StreamPath)) File.Delete(StreamPath);
            }
        }

    }

    /// <summary>
    /// Named stream payload to write into an OLE compound document.
    /// </summary>
    internal sealed class OfficeCompoundStream {
        internal OfficeCompoundStream(string name, byte[] bytes) {
            Name = name ?? throw new ArgumentNullException(nameof(name));
            _bytes = bytes ?? throw new ArgumentNullException(nameof(bytes));
            _byteOffset = 0;
            _byteCount = bytes.Length;
            _openRead = null;
            Segments = null;
            Length = bytes.LongLength;
        }

        internal OfficeCompoundStream(string name, byte[] bytes, int count) {
            Name = name ?? throw new ArgumentNullException(nameof(name));
            _bytes = bytes ?? throw new ArgumentNullException(nameof(bytes));
            if ((uint)count > (uint)bytes.Length) throw new ArgumentOutOfRangeException(nameof(count));
            _byteOffset = 0;
            _byteCount = count;
            _openRead = null;
            Segments = null;
            Length = count;
        }

        internal OfficeCompoundStream(string name, long length, Func<Stream> openRead) {
            Name = name ?? throw new ArgumentNullException(nameof(name));
            ArgumentOutOfRangeException.ThrowIfNegative(length);
            _bytes = null;
            _byteOffset = 0;
            _byteCount = 0;
            _openRead = openRead ?? throw new ArgumentNullException(nameof(openRead));
            Segments = null;
            Length = length;
        }

        /// <summary>Publishes owned buffers in order, without first assembling them into one array.</summary>
        internal OfficeCompoundStream(string name, IReadOnlyList<ArraySegment<byte>> segments) {
            Name = name ?? throw new ArgumentNullException(nameof(name));
            Segments = segments ?? throw new ArgumentNullException(nameof(segments));
            long length = 0;
            foreach (ArraySegment<byte> segment in segments) {
                if (segment.Array == null) throw new ArgumentException("A compound stream segment has no buffer.", nameof(segments));
                length = checked(length + segment.Count);
            }
            _bytes = null;
            _byteOffset = 0;
            _byteCount = 0;
            _openRead = null;
            Length = length;
        }

        internal IReadOnlyList<ArraySegment<byte>>? Segments { get; }

        internal string Name { get; }

        internal long Length { get; }

        // Byte-backed legacy document writers still use the original internal contract. Streaming payloads never
        // pass through this member, so preserving it does not reintroduce whole-stream buffering.
        internal byte[] Bytes => _bytes ?? throw new InvalidOperationException(
            "A streaming compound payload does not expose an in-memory byte array.");

        private readonly byte[]? _bytes;
        private readonly int _byteOffset;
        private readonly int _byteCount;
        private readonly Func<Stream>? _openRead;

        internal bool TryGetBuffer(out byte[]? bytes, out int offset, out int count) {
            bytes = _bytes;
            offset = _byteOffset;
            count = _byteCount;
            return bytes != null;
        }

        internal Stream OpenRead() {
            if (_bytes != null) return new MemoryStream(_bytes, _byteOffset, _byteCount, writable: false);
            if (Segments != null) {
                // Only mini streams below the 4 KiB cutoff are read back this way.
                var joined = new MemoryStream(checked((int)Length));
                foreach (ArraySegment<byte> segment in Segments) joined.Write(segment.Array!, segment.Offset, segment.Count);
                joined.Position = 0;
                return joined;
            }
            Stream stream = _openRead!();
            if (stream == null || !stream.CanRead) {
                stream?.Dispose();
                throw new InvalidDataException("A compound stream source did not return a readable stream.");
            }
            return stream;
        }
    }
}
