using System.Text;

#if OFFICEIMO_READER_CORE
namespace OfficeIMO.Reader.Internal.Compound {
#else
namespace OfficeIMO.Core.Internal {
#endif
    /// <summary>
    /// Reads OLE compound document containers used by legacy Office binary formats.
    /// </summary>
    internal static partial class OfficeCompoundFileReader {
        private const int HeaderSize = 512;
        private const int MiniSectorSize = 64;
        private const int DirectoryEntrySize = 128;
        // Every entry repeats the names of the storages around it, so deep storages holding many entries would need far more
        // memory for their paths than the file takes. Messages attached 16 levels deep need about 800 characters per entry.
        private const long MaxPathCharacters = 64L * 1024 * 1024;
        private const uint FreeSect = 0xffffffff;
        private const uint EndOfChain = 0xfffffffe;
        private static readonly byte[] Signature = { 0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1 };

        internal static bool TryRead(byte[] bytes, out Dictionary<string, byte[]> streams, out string? error) {
            bool result = TryRead(bytes, OfficeCompoundReadOptions.Default, out OfficeCompoundFile? compoundFile, out error);
            streams = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
            if (result && compoundFile != null) {
                foreach (KeyValuePair<string, byte[]> stream in compoundFile.Streams) {
                    streams[stream.Key] = stream.Value;
                }
            }

            return result;
        }

        internal static bool TryRead(byte[] bytes, out OfficeCompoundFile? compoundFile, out string? error) {
            return TryRead(bytes, OfficeCompoundReadOptions.Default, CancellationToken.None, out compoundFile, out error);
        }

        internal static bool TryRead(
            byte[] bytes,
            CancellationToken cancellationToken,
            out OfficeCompoundFile? compoundFile,
            out string? error) {
            return TryRead(bytes, OfficeCompoundReadOptions.Default, cancellationToken, out compoundFile, out error);
        }

        internal static bool TryRead(byte[] bytes, OfficeCompoundReadOptions options,
            out OfficeCompoundFile? compoundFile, out string? error) {
            return TryRead(bytes, options, CancellationToken.None, out compoundFile, out error);
        }

        internal static bool TryRead(
            byte[] bytes,
            OfficeCompoundReadOptions options,
            CancellationToken cancellationToken,
            out OfficeCompoundFile? compoundFile,
            out string? error) {
            compoundFile = null;
            error = null;

            try {
                cancellationToken.ThrowIfCancellationRequested();
                if (bytes == null || bytes.Length < HeaderSize || !HasSignature(bytes)) {
                    error = "The file does not start with the OLE compound document signature.";
                    return false;
                }
                ArgumentNullException.ThrowIfNull(options);

                ushort majorVersion = ReadUInt16(bytes, 26);
                ushort byteOrder = ReadUInt16(bytes, 28);
                ushort sectorShift = ReadUInt16(bytes, 30);
                ushort miniSectorShift = ReadUInt16(bytes, 32);
                if ((sectorShift != 9 && sectorShift != 12) || miniSectorShift != 6) {
                    error = $"Unsupported compound file sector sizes. SectorShift={sectorShift}, MiniSectorShift={miniSectorShift}.";
                    return false;
                }
                int sectorSize = 1 << sectorShift;
                int miniSectorSize = 1 << miniSectorShift;
                bool validVersion = (majorVersion == 3 && sectorSize == 512) || (majorVersion == 4 && sectorSize == 4096);
                if (!validVersion || byteOrder != 0xfffe) {
                    error = $"The OLE compound file could not be read. The header has an unsupported version or byte order. Version={majorVersion}, ByteOrder=0x{byteOrder:x4}.";
                    return false;
                }
                if (miniSectorSize != MiniSectorSize || bytes.Length < sectorSize) {
                    error = "The compound file is shorter than its declared header sector.";
                    return false;
                }

                int fatSectorCount = checked((int)ReadUInt32(bytes, 44));
                uint directoryStart = ReadUInt32(bytes, 48);
                uint miniCutoff = ReadUInt32(bytes, 56);
                uint miniFatStart = ReadUInt32(bytes, 60);
                int miniFatSectorCount = checked((int)ReadUInt32(bytes, 64));
                uint firstDifat = ReadUInt32(bytes, 68);
                int difatSectorCount = checked((int)ReadUInt32(bytes, 72));

                int physicalSectorCount = (bytes.Length - sectorSize) / sectorSize;
                long maximumPhysicalStreamBytes = checked((long)physicalSectorCount * sectorSize);
                ValidateAllocationTableCounts(
                    fatSectorCount,
                    difatSectorCount,
                    miniFatSectorCount,
                    physicalSectorCount,
                    sectorSize,
                    options.MaxTotalStreamBytes, options.PreserveResourceLimits);

                List<uint> fatSectorIds = ReadDifat(bytes, sectorSize, firstDifat, difatSectorCount, fatSectorCount, cancellationToken);
                uint[] fat = ReadFat(bytes, sectorSize, fatSectorIds, cancellationToken);
                var fatChain = new SectorChain(fat.Length);
                long maximumDirectoryBytes = checked((long)options.MaxDirectoryEntries * DirectoryEntrySize);
                ArraySegment<byte> directoryBytes = ReadRegularSegment(bytes, sectorSize, fat, fatChain, directoryStart, long.MaxValue,
                    maximumDirectoryBytes, cancellationToken, options.PreserveResourceLimits);
                List<DirectoryEntry> entries = ReadDirectoryEntries(
                    directoryBytes,
                    majorVersion,
                    options.MaxDirectoryEntries,
                    cancellationToken, options.PreserveResourceLimits);
                DirectoryEntry? root = entries.FirstOrDefault(entry => entry.ObjectType == 5);
                if (root == null) throw new InvalidDataException("Compound file root directory entry is missing.");
                if (root.Size < 0 || root.Size > maximumPhysicalStreamBytes) {
                    throw new InvalidDataException("Compound file mini stream exceeds configured or physical bounds.");
                }
                CheckConfiguredSize(root.Size, options.MaxTotalStreamBytes, "MaxTotalStreamBytes", options.PreserveResourceLimits,
                    "Compound file mini stream exceeds configured or physical bounds.", buffered: true);

                string[] streamPaths = BuildCompoundEntryPaths(entries, out List<string>? storagePaths, cancellationToken);
                DirectoryEntry[] streamEntries = entries.Where(entry => entry.ObjectType == 2).ToArray();
                if (streamEntries.Length > options.MaxStreamCount) {
                    throw AdmissionFailure("MaxStreamCount", streamEntries.Length, options.MaxStreamCount, options.PreserveResourceLimits,
                        $"Compound file stream count {streamEntries.Length} exceeds {options.MaxStreamCount}.");
                }
                long totalStreamBytes = 0;
                foreach (DirectoryEntry entry in streamEntries) {
                    cancellationToken.ThrowIfCancellationRequested();
                    string path = streamPaths[entry.Index];
                    if (entry.Size < 0) throw new InvalidDataException($"Compound stream '{entry.Name}' has unsupported size {entry.Size}.");
                    ValidateRegularStreamPhysicalBounds(path, entry.Size, miniCutoff, maximumPhysicalStreamBytes);
                    CheckStreamSize(entry.Name, entry.Size, options, buffered: true);
                    // The caller's own limits come first: they name the option, and the total is often derived from them.
                    options.StreamSizeValidator?.Invoke(path, entry.Size);
                    totalStreamBytes = checked(totalStreamBytes + entry.Size);
                    if (totalStreamBytes > options.MaxTotalStreamBytes) {
                        throw AdmissionFailure("MaxTotalStreamBytes", totalStreamBytes, options.MaxTotalStreamBytes, options.PreserveResourceLimits,
                            $"Compound stream bytes exceed {options.MaxTotalStreamBytes}.");
                    }
                }

                ValidateSeparateStreams(totalStreamBytes, bytes.Length);

                ArraySegment<byte> miniStream = root == null || root.StartSector == EndOfChain
                    ? new ArraySegment<byte>(Array.Empty<byte>())
                    : ReadRegularSegment(bytes, sectorSize, fat, fatChain, root.StartSector, root.Size, cancellationToken: cancellationToken);
                uint[] miniFat = miniFatStart == EndOfChain || miniFatSectorCount == 0
                    ? Array.Empty<uint>()
                    : BytesToUInt32Array(ReadRegularSegment(
                        bytes,
                        sectorSize,
                        fat,
                        fatChain,
                        miniFatStart,
                        (long)miniFatSectorCount * sectorSize,
                        cancellationToken: cancellationToken));

                var streams = new Dictionary<string, byte[]>(streamEntries.Length, StringComparer.OrdinalIgnoreCase);
                var miniChain = new SectorChain(miniFat.Length);
                Dictionary<string, long>? leftOutLengths = null;
                foreach (DirectoryEntry entry in streamEntries) {
                    cancellationToken.ThrowIfCancellationRequested();
                    string path = streamPaths[entry.Index];
                    // A damaged directory can name a path twice, and the last stream counts.
                    leftOutLengths?.Remove(path);
                    if (options.LeaveOutStream != null && entry.Size >= miniCutoff && entry.Size > 0) {
                        int length = FindRegularStream(bytes, sectorSize, fat, fatChain, entry.StartSector, entry.Size, long.MaxValue, cancellationToken, false);
                        if (options.LeaveOutStream(path, new ReadOnlySpan<byte>(bytes, fatChain.Offsets[0], Math.Min(sectorSize, length)))) {
                            leftOutLengths ??= new Dictionary<string, long>(StringComparer.OrdinalIgnoreCase);
                            leftOutLengths[path] = length;
                            streams[path] = Array.Empty<byte>();
                        } else {
                            streams[path] = CopyStreamSectors(new ArraySegment<byte>(bytes), fatChain.Offsets, sectorSize, length, cancellationToken);
                        }
                        continue;
                    }
                    byte[] data = entry.Size < miniCutoff
                        ? ReadMiniStream(miniStream, miniFat, miniChain, entry.StartSector, entry.Size, cancellationToken)
                        : ReadRegularStream(bytes, sectorSize, fat, fatChain, entry.StartSector, entry.Size, cancellationToken: cancellationToken);
                    streams[path] = data;
                }

                OfficeCompoundFileEntry rootEntry = CreateCompoundEntry(root!, "Root Entry");
                // Finding the paths proved the directory tree, so building the entries later cannot fail. A tree that leads
                // back to its root is walked differently there, so its entries are built now.
                compoundFile = storagePaths == null
                    ? new OfficeCompoundFile(streams, BuildCompoundEntries(entries, out _, cancellationToken, streamPaths), rootEntry) { LeftOutLengths = leftOutLengths }
                    : new OfficeCompoundFile(streams, () => BuildCompoundEntries(entries, out _, CancellationToken.None, streamPaths),
                        storagePaths, rootEntry) { LeftOutLengths = leftOutLengths };
                return true;
            } catch (Exception ex) when (ex is IOException || ex is ArgumentException || ex is InvalidDataException || ex is OverflowException || ex is IndexOutOfRangeException) {
                compoundFile = null;
                error = $"The OLE compound file could not be read. {ex.Message}";
                return false;
            }
        }

        /// <summary>
        /// Rejects allocation-table declarations before any table-sized buffer is created.
        /// </summary>
        private static void ValidateAllocationTableCounts(
            int fatSectorCount,
            int difatSectorCount,
            int miniFatSectorCount,
            int physicalSectorCount,
            int sectorSize,
            long maximumTableBytes, bool preserveResourceLimits = false) {
            long miniFatBytes = checked((long)miniFatSectorCount * sectorSize);
            int failedCount = fatSectorCount > physicalSectorCount ? FatSectorsField
                : miniFatSectorCount > physicalSectorCount ? MiniFatSectorsField
                : difatSectorCount > physicalSectorCount ? DifatSectorsField : -1;
            if (failedCount >= 0)
                throw Corrupt(failedCount, "Compound allocation table counts exceed configured or physical bounds.");
            if (miniFatBytes > maximumTableBytes)
                throw AdmissionFailure("MaxAllocationTableBytes", miniFatBytes, maximumTableBytes, preserveResourceLimits,
                    "Compound allocation table counts exceed configured or physical bounds.");
        }

        /// <summary>Separates a configured or array-buffer admission ceiling from physical format validation.</summary>
        private static void CheckConfiguredSize(long value, long maximum, string limitName,
            bool preserveResourceLimits, string compatibilityMessage, bool buffered = false) {
            long effectiveMaximum = buffered ? Math.Min(maximum, int.MaxValue) : maximum;
            if (value > effectiveMaximum)
                throw AdmissionFailure(limitName, value, effectiveMaximum, preserveResourceLimits, compatibilityMessage);
        }

        /// <summary>Checks one stream against the configured size, and writes the message only for a stream that fails.</summary>
        private static void CheckStreamSize(string name, long size, OfficeCompoundReadOptions options, bool buffered = false) {
            if (size > (buffered ? Math.Min(options.MaxStreamBytes, int.MaxValue) : options.MaxStreamBytes))
                CheckConfiguredSize(size, options.MaxStreamBytes, "MaxStreamBytes", options.PreserveResourceLimits,
                    $"Compound stream '{name}' has unsupported size {size}.", buffered);
        }

        /// <summary>Changes only native configured admission. Exceptions raised by caller validators are not translated.</summary>
        private static Exception AdmissionFailure(string limitName, long actual, long maximum,
            bool preserveResourceLimits, string compatibilityMessage) => preserveResourceLimits
                ? new OfficeCompoundStreamLimitExceededException(limitName, actual, maximum)
                : new InvalidDataException(compatibilityMessage);

        /// <summary>
        /// Rejects regular-stream declarations that cannot fit in the compound file before chain-sized storage is allocated.
        /// </summary>
        private static void ValidateRegularStreamPhysicalBounds(
            string path,
            long size,
            uint miniCutoff,
            long maximumPhysicalStreamBytes,
            long sizeOffset = -1) {
            if (size >= miniCutoff && size > maximumPhysicalStreamBytes) {
                string message = $"Compound stream '{path}' exceeds physical bounds.";
                throw sizeOffset < 0 ? new InvalidDataException(message) : Corrupt(sizeOffset, message);
            }
        }

        /// <summary>
        /// Rejects directories whose streams together hold more than the file. Streams never share sectors, and reading shared
        /// ones would copy the same bytes for every directory entry that names them.
        /// </summary>
        private static void ValidateSeparateStreams(long totalStreamBytes, long fileBytes) {
            if (totalStreamBytes > fileBytes) throw new InvalidDataException("Compound streams share sectors: together they declare more bytes than the file holds.");
        }

        private static bool HasSignature(byte[] bytes) {
            for (int i = 0; i < Signature.Length; i++) {
                if (bytes[i] != Signature[i]) return false;
            }

            return true;
        }

        private static List<uint> ReadDifat(
            byte[] bytes,
            int sectorSize,
            uint firstDifat,
            int difatSectorCount,
            int fatSectorCount,
            CancellationToken cancellationToken) {
            var result = new List<uint>(fatSectorCount);
            var visitedFatSectors = new HashSet<uint>();
            for (int i = 0; i < 109 && result.Count < fatSectorCount; i++) {
                uint sector = ReadUInt32(bytes, 76 + i * 4);
                if (sector != FreeSect && !visitedFatSectors.Add(sector)) throw new InvalidDataException("Duplicate FAT sector reference.");
                if (sector != FreeSect) result.Add(sector);
            }

            uint next = firstDifat;
            var visitedDifatSectors = new HashSet<uint>();
            int entriesPerSector = sectorSize / 4 - 1;
            for (int d = 0; d < difatSectorCount && next != EndOfChain && result.Count < fatSectorCount; d++) {
                cancellationToken.ThrowIfCancellationRequested();
                if (!visitedDifatSectors.Add(next)) throw new InvalidDataException("Cyclic DIFAT sector chain.");
                int offset = SectorOffset(next, sectorSize);
                for (int i = 0; i < entriesPerSector && result.Count < fatSectorCount; i++) {
                    uint sector = ReadUInt32(bytes, offset + i * 4);
                    if (sector != FreeSect && !visitedFatSectors.Add(sector)) throw new InvalidDataException("Duplicate FAT sector reference.");
                    if (sector != FreeSect) result.Add(sector);
                }

                next = ReadUInt32(bytes, offset + entriesPerSector * 4);
            }

            if (result.Count != fatSectorCount) throw new InvalidDataException("The DIFAT does not reference the declared FAT sector count.");

            return result;
        }

        private static uint[] ReadFat(
            byte[] bytes,
            int sectorSize,
            List<uint> fatSectorIds,
            CancellationToken cancellationToken) {
            int entriesPerSector = sectorSize / 4;
            var entries = new uint[checked(fatSectorIds.Count * entriesPerSector)];
            int index = 0;
            foreach (uint sector in fatSectorIds) {
                cancellationToken.ThrowIfCancellationRequested();
                int offset = SectorOffset(sector, sectorSize);
                if (BitConverter.IsLittleEndian && offset >= 0 && offset <= bytes.Length - sectorSize) {
                    Buffer.BlockCopy(bytes, offset, entries, index * 4, sectorSize);
                    index += entriesPerSector;
                    continue;
                }
                for (int i = 0; i < entriesPerSector; i++) {
                    entries[index++] = ReadUInt32(bytes, offset + i * 4);
                }
            }

            return entries;
        }

        private static byte[] ReadRegularStream(byte[] bytes, int sectorSize, uint[] fat, SectorChain chain, uint startSector, long size,
            CancellationToken cancellationToken) =>
            CopyStreamSectors(new ArraySegment<byte>(bytes), chain.Offsets, sectorSize,
                FindRegularStream(bytes, sectorSize, fat, chain, startSector, size, long.MaxValue, cancellationToken, false), cancellationToken);

        /// <summary>
        /// Reads a stream that only this reader looks at. Its sectors usually follow each other, and are then used in place.
        /// </summary>
        private static ArraySegment<byte> ReadRegularSegment(byte[] bytes, int sectorSize, uint[] fat, SectorChain chain, uint startSector, long size,
            long maximumBytes = long.MaxValue,
            CancellationToken cancellationToken = default, bool preserveResourceLimits = false) {
            int length = FindRegularStream(bytes, sectorSize, fat, chain, startSector, size, maximumBytes, cancellationToken, preserveResourceLimits);
            if (length == 0) return new ArraySegment<byte>(Array.Empty<byte>());
            for (int index = 1; index < chain.Offsets.Count; index++) {
                if (chain.Offsets[index] != chain.Offsets[index - 1] + sectorSize)
                    return new ArraySegment<byte>(CopyStreamSectors(new ArraySegment<byte>(bytes), chain.Offsets, sectorSize, length, cancellationToken));
            }
            return new ArraySegment<byte>(bytes, chain.Offsets[0], length);
        }

        /// <summary>Collects the sectors of a stream in <paramref name="chain"/> and returns its length.</summary>
        private static int FindRegularStream(byte[] bytes, int sectorSize, uint[] fat, SectorChain chain, uint startSector, long size,
            long maximumBytes, CancellationToken cancellationToken, bool preserveResourceLimits) {
            chain.Begin();
            if (size == 0) return 0;
            if (startSector == EndOfChain) {
                if (size == long.MaxValue) return 0;
                throw new InvalidDataException("A non-empty compound stream has no sector chain.");
            }

            bool sizeKnown = size != long.MaxValue;
            // Prove the chain before allocating its result; declared sizes are untrusted.
            int written = 0;
            uint sector = startSector;
            while (sector != EndOfChain && sector != FreeSect) {
                cancellationToken.ThrowIfCancellationRequested();
                if (sector >= fat.Length || !chain.Visit(sector)) {
                    throw new InvalidDataException("Invalid compound file sector chain.");
                }

                int offset = SectorOffset(sector, sectorSize);
                if (offset < 0 || offset + sectorSize > bytes.Length) {
                    throw new InvalidDataException("Compound file sector points outside the file.");
                }
                if (written > maximumBytes - sectorSize) {
                    throw AdmissionFailure("MaxDirectoryEntries", written / DirectoryEntrySize + sectorSize / DirectoryEntrySize,
                        maximumBytes / DirectoryEntrySize, preserveResourceLimits,
                        $"Compound directory entry count exceeds {maximumBytes / DirectoryEntrySize}.");
                }

                int count = sizeKnown ? (int)Math.Min(sectorSize, size - written) : sectorSize;
                chain.Offsets.Add(offset);
                written += count;
                sector = fat[sector];
                if (sizeKnown && written >= size) {
                    break;
                }
            }

            if (sizeKnown && written < size) {
                throw new InvalidDataException("Compound file sector chain is shorter than the declared stream size.");
            }

            return written;
        }

        /// <summary>Copies a validated sector chain into one array at its exact stream length.</summary>
        private static byte[] CopyStreamSectors(ArraySegment<byte> source, List<int> offsets, int sectorSize, int length,
            CancellationToken cancellationToken) {
            if (length == 0) return Array.Empty<byte>();
#if NET8_0_OR_GREATER
            // The chain was proven to fill the whole length.
            byte[] data = GC.AllocateUninitializedArray<byte>(length);
#else
            var data = new byte[length];
#endif
            int written = 0;
            foreach (int offset in offsets) {
                cancellationToken.ThrowIfCancellationRequested();
                int count = Math.Min(Math.Min(sectorSize, source.Count - offset), length - written);
                Buffer.BlockCopy(source.Array!, source.Offset + offset, data, written, count);
                written += count;
            }
            return data;
        }

        private static byte[] ReadMiniStream(
            ArraySegment<byte> miniStream,
            uint[] miniFat,
            SectorChain chain,
            uint startSector,
            long size,
            CancellationToken cancellationToken) {
            if (size == 0) return Array.Empty<byte>();
            if (startSector == EndOfChain) throw new InvalidDataException("A non-empty mini stream has no sector chain.");

            chain.Begin();
            int written = 0;
            uint sector = startSector;
            while (sector != EndOfChain && sector != FreeSect) {
                cancellationToken.ThrowIfCancellationRequested();
                if (sector >= miniFat.Length || !chain.Visit(sector)) {
                    throw new InvalidDataException("Invalid compound file mini sector chain.");
                }

                int offset = checked((int)sector * MiniSectorSize);
                if (offset < 0 || offset > miniStream.Count) {
                    throw new InvalidDataException("Compound file mini sector points outside the mini stream.");
                }

                int count = (int)Math.Min(Math.Min(MiniSectorSize, miniStream.Count - offset), size - written);
                chain.Offsets.Add(offset);
                written += count;
                sector = miniFat[sector];
                if (written >= size) {
                    break;
                }
            }

            if (written < size) throw new InvalidDataException("Mini sector chain is shorter than the declared stream size.");

            return CopyStreamSectors(miniStream, chain.Offsets, MiniSectorSize, written, cancellationToken);
        }

        /// <summary>The sectors of one chain at a time. It is reused for every stream of a file.</summary>
        private sealed class SectorChain {
            private readonly int[] _visitedBy;
            private int _chain;

            internal SectorChain(int sectorCount) {
                _visitedBy = new int[sectorCount];
            }

            internal List<int> Offsets { get; } = new List<int>();

            internal void Begin() {
                _chain++;
                Offsets.Clear();
            }

            /// <summary>Returns false when the current chain already holds the sector.</summary>
            internal bool Visit(uint sector) {
                if (_visitedBy[sector] == _chain) return false;
                _visitedBy[sector] = _chain;
                return true;
            }
        }

        private static List<DirectoryEntry> ReadDirectoryEntries(
            byte[] directoryBytes, ushort majorVersion, int maximumEntries,
            CancellationToken cancellationToken = default, bool preserveResourceLimits = false) =>
            ReadDirectoryEntries(new ArraySegment<byte>(directoryBytes), majorVersion, maximumEntries, cancellationToken, preserveResourceLimits);

        private static List<DirectoryEntry> ReadDirectoryEntries(
            ArraySegment<byte> directory, ushort majorVersion, int maximumEntries,
            CancellationToken cancellationToken, bool preserveResourceLimits) {
            byte[] directoryBytes = directory.Array!;
            int end = directory.Offset + directory.Count;
            var result = new List<DirectoryEntry>(Math.Min(maximumEntries, directory.Count / DirectoryEntrySize));
            for (int offset = directory.Offset; offset + DirectoryEntrySize <= end; offset += DirectoryEntrySize) {
                cancellationToken.ThrowIfCancellationRequested();
                if (result.Count >= maximumEntries) throw AdmissionFailure("MaxDirectoryEntries", (long)result.Count + 1,
                    maximumEntries, preserveResourceLimits, $"Compound directory entry count exceeds {maximumEntries}.");
                ushort nameLength = ReadUInt16(directoryBytes, offset + 64);
                byte objectType = directoryBytes[offset + 66];
                string name = objectType == 0 || nameLength < 2 || nameLength > 64
                    ? string.Empty
                    : ReadUtf16(directoryBytes, offset, nameLength - 2);

                result.Add(new DirectoryEntry(
                    result.Count,
                    name,
                    objectType,
                    ReadUInt32(directoryBytes, offset + 68),
                    ReadUInt32(directoryBytes, offset + 72),
                    ReadUInt32(directoryBytes, offset + 76),
                    ReadGuid(directoryBytes, offset + 80),
                    ReadUInt32(directoryBytes, offset + 96),
                    ReadUInt64(directoryBytes, offset + 100),
                    ReadUInt64(directoryBytes, offset + 108),
                    ReadUInt32(directoryBytes, offset + 116),
                    majorVersion == 3
                        ? ReadUInt32(directoryBytes, offset + 120)
                        : checked((long)ReadUInt64(directoryBytes, offset + 120))));
            }

            return result;
        }

        private static IReadOnlyList<OfficeCompoundFileEntry>
            BuildCompoundEntries(IReadOnlyList<DirectoryEntry> entries,
                CancellationToken cancellationToken = default) =>
            BuildCompoundEntries(entries, out _, cancellationToken);

        private static IReadOnlyList<OfficeCompoundFileEntry>
            BuildCompoundEntries(IReadOnlyList<DirectoryEntry> entries,
                out int invalidTreeEntry, CancellationToken cancellationToken = default,
                string[]? knownPaths = null) {
            // invalidTreeEntry is the first directory entry that breaks the tree, or -1.
            var result = new List<OfficeCompoundFileEntry>(entries.Count);
            DirectoryEntry? root = entries.FirstOrDefault(entry => entry.ObjectType == 5);
            var visited = new bool[entries.Count];
            invalidTreeEntry = root == null ? 0 : -1;
            if (root != null) {
                // The allocation root cannot also be a sibling or descendant.
                visited[root.Index] = true;
                if (root.LeftSiblingId != FreeSect || root.RightSiblingId != FreeSect) invalidTreeEntry = root.Index;
                long pathCharacters = 0;
                TraverseDirectoryTree(entries, root.ChildId, root.Index, string.Empty,
                    result, visited, ref invalidTreeEntry, 0, knownPaths, ref pathCharacters, cancellationToken);
            }
            // Reachability is a raw entry identity, independent of the compatibility
            // aliases below, which may coalesce equal unqualified lookup names.
            if (invalidTreeEntry < 0) {
                DirectoryEntry? unreachable = entries.FirstOrDefault(entry =>
                    entry.ObjectType != 0 && !visited[entry.Index]);
                if (unreachable != null) invalidTreeEntry = unreachable.Index;
            }

            var paths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (OfficeCompoundFileEntry entry in result) {
                cancellationToken.ThrowIfCancellationRequested();
                paths.Add(entry.Path);
            }
            foreach (DirectoryEntry entry in entries) {
                cancellationToken.ThrowIfCancellationRequested();
                if (entry.ObjectType == 0 || string.IsNullOrEmpty(entry.Name)) {
                    continue;
                }

                if (paths.Add(entry.Name)) {
                    result.Add(CreateCompoundEntry(entry, entry.Name, isFallback: true));
                }
            }

            cancellationToken.ThrowIfCancellationRequested();
            return result
                .OrderBy(entry => entry.Path, StringComparer.OrdinalIgnoreCase)
                .ToArray();
        }

        private static string[] BuildCompoundEntryPaths(
            IReadOnlyList<DirectoryEntry> entries,
            CancellationToken cancellationToken = default) =>
            BuildCompoundEntryPaths(entries, out _, cancellationToken);

        /// <summary>
        /// Finds the path of every entry, by entry index. An entry outside the tree has its name.
        /// <paramref name="storagePaths"/> receives the paths of the storages in the tree, or null for a damaged tree that
        /// leads back to its root, where the paths alone do not tell them.
        /// </summary>
        private static string[] BuildCompoundEntryPaths(
            IReadOnlyList<DirectoryEntry> entries,
            out List<string>? storagePaths,
            CancellationToken cancellationToken) {
            storagePaths = new List<string>();
            var result = new string[entries.Count];
            DirectoryEntry? root = entries.FirstOrDefault(entry => entry.ObjectType == 5);
            if (root != null) {
                var visited = new bool[entries.Count];
                long pathCharacters = 0;
                TraverseDirectoryTree(entries, root.ChildId, string.Empty,
                    result, storagePaths, visited, 0, ref pathCharacters, cancellationToken);
                if (visited[root.Index]) storagePaths = null;
            }

            cancellationToken.ThrowIfCancellationRequested();
            for (int index = 0; index < result.Length; index++) result[index] ??= entries[index].Name;

            return result;
        }

        private static void TraverseDirectoryTree(
            IReadOnlyList<DirectoryEntry> entries,
            uint entryId,
            int linkOwner,
            string parentPath,
            List<OfficeCompoundFileEntry> result,
            bool[] visited,
            ref int invalidTreeEntry,
            int depth,
            string[]? knownPaths,
            ref long pathCharacters,
            CancellationToken cancellationToken) {
            if (depth > 256) throw new InvalidDataException("Compound directory tree exceeds the supported depth.");
            // Some writers chain the entries of a storage through their right links, so only other links nest.
            while (true) {
                cancellationToken.ThrowIfCancellationRequested();
                if (entryId == FreeSect) return;
                // A link out of range or back to a visited entry is the linking entry's fault.
                if (entryId >= entries.Count) {
                    MarkInvalidTreeEntry(ref invalidTreeEntry, linkOwner);
                    return;
                }

                DirectoryEntry entry = entries[(int)entryId];
                if (visited[entry.Index]) {
                    MarkInvalidTreeEntry(ref invalidTreeEntry, linkOwner);
                    return;
                }
                visited[entry.Index] = true;
                if ((entry.ObjectType != 1 && entry.ObjectType != 2) || string.IsNullOrEmpty(entry.Name)
                    || (entry.ObjectType == 2 && entry.ChildId != FreeSect)) {
                    MarkInvalidTreeEntry(ref invalidTreeEntry, entry.Index);
                }

                TraverseDirectoryTree(entries, entry.LeftSiblingId, entry.Index, parentPath,
                    result, visited, ref invalidTreeEntry, depth + 1, knownPaths, ref pathCharacters, cancellationToken);
                if (entry.ObjectType != 0 && !string.IsNullOrEmpty(entry.Name)) {
                    string path = GetEntryPath(parentPath, entry, knownPaths, ref pathCharacters);
                    result.Add(CreateCompoundEntry(entry, path, directoryOrder: result.Count));
                    if (entry.ObjectType == 1 || entry.ObjectType == 5) {
                        TraverseDirectoryTree(entries, entry.ChildId, entry.Index, path,
                            result, visited, ref invalidTreeEntry, depth + 1, knownPaths, ref pathCharacters, cancellationToken);
                    }
                }

                entryId = entry.RightSiblingId;
                linkOwner = entry.Index;
            }
        }

        /// <summary>Joins an entry to its storage, reusing the path found by an earlier traversal when it is the same one.</summary>
        private static string GetEntryPath(string parentPath, DirectoryEntry entry, string[]? knownPaths, ref long pathCharacters) {
            if (string.IsNullOrEmpty(parentPath)) return entry.Name;
            if (knownPaths?[entry.Index] is { } known
                && known.Length == parentPath.Length + 1 + entry.Name.Length && known[parentPath.Length] == '/'
                && known.StartsWith(parentPath, StringComparison.Ordinal)
                && known.EndsWith(entry.Name, StringComparison.Ordinal)) {
                return known;
            }
            return JoinPath(parentPath, entry.Name, ref pathCharacters);
        }

        private static string JoinPath(string parentPath, string name, ref long pathCharacters) {
            pathCharacters += parentPath.Length + 1 + name.Length;
            if (pathCharacters > MaxPathCharacters) throw new InvalidDataException("Compound directory paths exceed the supported total length.");
            return parentPath + "/" + name;
        }

        private static void MarkInvalidTreeEntry(ref int invalidTreeEntry, int index) {
            if (invalidTreeEntry < 0) invalidTreeEntry = index;
        }

        private static void TraverseDirectoryTree(
            IReadOnlyList<DirectoryEntry> entries,
            uint entryId,
            string parentPath,
            string[] result,
            List<string> storagePaths,
            bool[] visited,
            int depth,
            ref long pathCharacters,
            CancellationToken cancellationToken) {
            if (depth > 256) throw new InvalidDataException("Compound directory tree exceeds the supported depth.");
            while (true) {
                cancellationToken.ThrowIfCancellationRequested();
                if (entryId == FreeSect || entryId == EndOfChain || entryId >= entries.Count) {
                    return;
                }

                DirectoryEntry entry = entries[(int)entryId];
                if (visited[entry.Index]) {
                    return;
                }
                visited[entry.Index] = true;

                TraverseDirectoryTree(entries, entry.LeftSiblingId, parentPath,
                    result, storagePaths, visited, depth + 1, ref pathCharacters, cancellationToken);
                if (entry.ObjectType != 0 && !string.IsNullOrEmpty(entry.Name)) {
                    string path = string.IsNullOrEmpty(parentPath) ? entry.Name : JoinPath(parentPath, entry.Name, ref pathCharacters);
                    result[entry.Index] = path;
                    if (entry.ObjectType == 1 || entry.ObjectType == 5) {
                        storagePaths.Add(path);
                        TraverseDirectoryTree(entries, entry.ChildId, path,
                            result, storagePaths, visited, depth + 1, ref pathCharacters, cancellationToken);
                    }
                }

                entryId = entry.RightSiblingId;
            }
        }

        private static uint[] BytesToUInt32Array(byte[] bytes, CancellationToken cancellationToken = default) =>
            BytesToUInt32Array(new ArraySegment<byte>(bytes), cancellationToken);

        private static uint[] BytesToUInt32Array(ArraySegment<byte> bytes, CancellationToken cancellationToken = default) {
            uint[] result = new uint[bytes.Count / 4];
            if (BitConverter.IsLittleEndian) {
                cancellationToken.ThrowIfCancellationRequested();
                Buffer.BlockCopy(bytes.Array!, bytes.Offset, result, 0, result.Length * 4);
                return result;
            }
            for (int i = 0; i < result.Length; i++) {
                cancellationToken.ThrowIfCancellationRequested();
                result[i] = ReadUInt32(bytes.Array!, bytes.Offset + i * 4);
            }

            return result;
        }

        // Header and directory-entry fields that corruption reports point at.
        private const int VersionField = 26, ByteOrderField = 28, SectorShiftField = 30, MiniSectorShiftField = 32,
            DirectorySectorsField = 40, FatSectorsField = 44, DirectoryStartField = 48, MiniCutoffField = 56,
            MiniFatStartField = 60, MiniFatSectorsField = 64, DifatStartField = 68, DifatSectorsField = 72, HeaderDifatField = 76;
        private const int EntryStartField = 116, EntrySizeField = 120;

        /// <summary>Malformed compound data at <paramref name="offset"/>, counted from the start of the compound file.</summary>
        private static InvalidDataException Corrupt(long offset, string message) =>
#if OFFICEIMO_READER_CORE
            // Reader.Core has no archive consumer of the offset fields, so the offset is kept in the message only.
            new InvalidDataException($"{message.TrimEnd('.')} (byte {offset}).");
#else
            OfficeCorruptData.At("Compound file", offset, message);
#endif

        /// <summary>Where <paramref name="sector"/> starts, counted from the start of the compound file.</summary>
        private static long SectorStart(uint sector, int sectorSize) => ((long)sector + 1) * sectorSize;

        /// <summary>Where the FAT entry that follows <paramref name="sector"/> is stored, or the header's FAT sector count
        /// when the FAT doesn't reach that sector.</summary>
        private static long FatEntryOffset(uint sector, int sectorSize, IReadOnlyList<uint> fatSectorIds) {
            int perSector = sectorSize / 4;
            long index = sector / perSector;
            return index < fatSectorIds.Count ? SectorStart(fatSectorIds[(int)index], sectorSize) + sector % perSector * 4L : FatSectorsField;
        }

        /// <summary>Where byte <paramref name="position"/> of a stream stored in the regular sectors <paramref name="chain"/>
        /// lies in the compound file.</summary>
        private static long ChainOffset(IReadOnlyList<uint> chain, long position, int sectorSize) =>
            SectorStart(chain[(int)(position / sectorSize)], sectorSize) + position % sectorSize;

        private static int SectorOffset(uint sector, int sectorSize) {
            // CFB version 4 pads the fixed 512-byte header structure to one full 4096-byte header sector.
            // In every CFB version, sector 0 therefore starts at one declared sector size from the file start.
            return checked(((int)sector + 1) * sectorSize);
        }

        /// <summary>Decodes UTF-16 text the way <see cref="Encoding.Unicode"/> does.</summary>
        internal static string ReadUtf16(byte[] bytes, int offset, int count) {
#if NET8_0_OR_GREATER
            if (BitConverter.IsLittleEndian && count % 2 == 0) {
                ReadOnlySpan<char> text = System.Runtime.InteropServices.MemoryMarshal.Cast<byte, char>(bytes.AsSpan(offset, count));
                // Only surrogates can be malformed, so any other text is copied as it is.
                if (text.IndexOfAnyInRange('\uD800', '\uDFFF') < 0) return text.ToString();
            }
#endif
            return Encoding.Unicode.GetString(bytes, offset, count);
        }

        private static ushort ReadUInt16(byte[] bytes, int offset) {
            if (offset < 0 || offset + 2 > bytes.Length) throw new InvalidDataException("Unexpected end of compound file.");
            return (ushort)(bytes[offset] | (bytes[offset + 1] << 8));
        }

        private static uint ReadUInt32(byte[] bytes, int offset) {
            if (offset < 0 || offset + 4 > bytes.Length) throw new InvalidDataException("Unexpected end of compound file.");
            return (uint)(bytes[offset]
                | (bytes[offset + 1] << 8)
                | (bytes[offset + 2] << 16)
                | (bytes[offset + 3] << 24));
        }

        private static ulong ReadUInt64(byte[] bytes, int offset) {
            uint low = ReadUInt32(bytes, offset);
            uint high = ReadUInt32(bytes, offset + 4);
            return low | ((ulong)high << 32);
        }

        private static Guid ReadGuid(byte[] bytes, int offset) {
#if NET8_0_OR_GREATER
            return new Guid(new ReadOnlySpan<byte>(bytes, offset, 16));
#else
            var value = new byte[16];
            Buffer.BlockCopy(bytes, offset, value, 0, value.Length);
            return new Guid(value);
#endif
        }

        private static OfficeCompoundFileEntry CreateCompoundEntry(DirectoryEntry entry, string path,
            bool isFallback = false, int directoryOrder = int.MaxValue) =>
            new OfficeCompoundFileEntry(entry.Name, path, entry.ObjectType, entry.Size,
                isFallback, entry.ClassId, entry.StateBits, entry.CreationTime, entry.ModifiedTime,
                directoryOrder, entry.Index);

        private sealed class DirectoryEntry {
            internal DirectoryEntry(int index, string name, byte objectType, uint leftSiblingId,
                uint rightSiblingId, uint childId, Guid classId, uint stateBits, ulong creationTime,
                ulong modifiedTime, uint startSector, long size) {
                Index = index;
                Name = name;
                ObjectType = objectType;
                LeftSiblingId = leftSiblingId;
                RightSiblingId = rightSiblingId;
                ChildId = childId;
                ClassId = classId;
                StateBits = stateBits;
                CreationTime = creationTime;
                ModifiedTime = modifiedTime;
                StartSector = startSector;
                Size = size;
            }

            internal int Index { get; }

            internal string Name { get; }

            internal byte ObjectType { get; }

            internal uint LeftSiblingId { get; }

            internal uint RightSiblingId { get; }

            internal uint ChildId { get; }

            internal Guid ClassId { get; }

            internal uint StateBits { get; }

            internal ulong CreationTime { get; }

            internal ulong ModifiedTime { get; }

            internal uint StartSector { get; }

            internal long Size { get; }
        }
    }

    /// <summary>
    /// Resource limits used while decoding a compound file.
    /// </summary>
    internal sealed class OfficeCompoundReadOptions {
        internal static OfficeCompoundReadOptions Default { get; } = new OfficeCompoundReadOptions();

        internal OfficeCompoundReadOptions(int maxDirectoryEntries = 65536, int maxStreamCount = 32768,
            long maxStreamBytes = 256L * 1024L * 1024L, long maxTotalStreamBytes = 512L * 1024L * 1024L,
            Action<string, long>? streamSizeValidator = null, bool preserveResourceLimits = false) {
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxDirectoryEntries);
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxStreamCount);
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxStreamBytes);
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxTotalStreamBytes);
            MaxDirectoryEntries = maxDirectoryEntries;
            MaxStreamCount = maxStreamCount;
            MaxStreamBytes = maxStreamBytes;
            MaxTotalStreamBytes = maxTotalStreamBytes;
            StreamSizeValidator = streamSizeValidator;
            PreserveResourceLimits = preserveResourceLimits;
        }

        /// <summary>The default limits, raised so that a stream may be as large as the file it is in.</summary>
        internal static OfficeCompoundReadOptions ForFile(long length, bool preserveResourceLimits = false) =>
            new OfficeCompoundReadOptions(maxStreamBytes: Math.Max(Default.MaxStreamBytes, length),
                maxTotalStreamBytes: Math.Max(Default.MaxTotalStreamBytes, length), preserveResourceLimits: preserveResourceLimits);

        internal int MaxDirectoryEntries { get; }

        internal int MaxStreamCount { get; }

        internal long MaxStreamBytes { get; }

        internal long MaxTotalStreamBytes { get; }

        internal Action<string, long>? StreamSizeValidator { get; }

        /// <summary>
        /// Decides from the path and the first bytes of a stream in regular sectors whether its content is not needed. Its size
        /// and sectors are checked like those of the others. Only reading from an array uses it.
        /// </summary>
        internal LeaveOutStream? LeaveOutStream { get; set; }

        /// <summary>Opts into structured native admission failures. Caller validator exceptions always propagate independently.</summary>
        internal bool PreserveResourceLimits { get; }
    }

    /// <summary>Returns true for a stream whose content the caller does not need.</summary>
    internal delegate bool LeaveOutStream(string path, ReadOnlySpan<byte> start);

    /// <summary>Signals a path-aware stream-size rejection before compound stream bytes are buffered.</summary>
    internal sealed class OfficeCompoundStreamLimitExceededException : Exception {
        internal OfficeCompoundStreamLimitExceededException(string limitName, long actualValue, long maximumValue)
            : base($"{limitName} exceeded: {actualValue} is greater than {maximumValue}.") {
            LimitName = limitName;
            ActualValue = actualValue;
            MaximumValue = maximumValue;
        }

        internal string LimitName { get; }

        internal long ActualValue { get; }

        internal long MaximumValue { get; }
    }
}
