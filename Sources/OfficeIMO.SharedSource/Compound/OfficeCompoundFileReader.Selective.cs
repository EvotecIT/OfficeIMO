#if OFFICEIMO_READER_CORE
namespace OfficeIMO.Reader.Internal.Compound {
#else
namespace OfficeIMO.Core.Internal {
#endif
    internal static partial class OfficeCompoundFileReader {
        /// <summary>Reads metadata streams while copying selected payload streams to caller-owned destinations.</summary>
        internal static bool TryReadSelective(Stream stream, OfficeCompoundReadOptions options,
            Func<string, long, bool> externalize,
            Func<string, long, Stream> openExternalDestination,
            out OfficeCompoundFile? compoundFile, out string? error) =>
            TryReadSelective(stream, options, externalize,
                openExternalDestination, CancellationToken.None,
                out compoundFile, out error);

        internal static bool TryReadSelective(Stream stream,
            OfficeCompoundReadOptions options,
            Func<string, long, bool> externalize,
            Func<string, long, Stream> openExternalDestination,
            CancellationToken cancellationToken,
            out OfficeCompoundFile? compoundFile, out string? error) {
            compoundFile = null;
            error = null;
            ArgumentNullException.ThrowIfNull(stream);
            ArgumentNullException.ThrowIfNull(options);
            ArgumentNullException.ThrowIfNull(externalize);
            ArgumentNullException.ThrowIfNull(openExternalDestination);
            if (!stream.CanRead || !stream.CanSeek) {
                error = "Selective compound reading requires a readable seekable stream.";
                return false;
            }

            long originalPosition = stream.Position;
            try {
                cancellationToken.ThrowIfCancellationRequested();
                long basePosition = originalPosition;
                long remainingBytes = checked(stream.Length - basePosition);
                if (remainingBytes < HeaderSize) {
                    error = "The compound file is shorter than its header.";
                    return false;
                }
                byte[] header = ReadAt(stream, basePosition, HeaderSize,
                    cancellationToken);
                if (!HasSignature(header)) {
                    error = "The file does not start with the OLE compound document signature.";
                    return false;
                }

                ushort majorVersion = ReadUInt16(header, 26);
                ushort byteOrder = ReadUInt16(header, 28);
                ushort sectorShift = ReadUInt16(header, 30);
                ushort miniSectorShift = ReadUInt16(header, 32);
                if ((sectorShift != 9 && sectorShift != 12) || miniSectorShift != 6) {
                    throw new InvalidDataException("Unsupported compound file sector sizes.");
                }
                int sectorSize = 1 << sectorShift;
                bool validVersion = (majorVersion == 3 && sectorSize == 512) ||
                    (majorVersion == 4 && sectorSize == 4096);
                if (!validVersion || byteOrder != 0xfffe || remainingBytes < sectorSize) {
                    throw new InvalidDataException("Unsupported compound file version or byte order.");
                }

                int physicalSectorCount = checked((int)((remainingBytes - sectorSize) / sectorSize));
                long maximumPhysicalStreamBytes = checked((long)physicalSectorCount * sectorSize);
                int fatSectorCount = checked((int)ReadUInt32(header, 44));
                uint directoryStart = ReadUInt32(header, 48);
                uint miniCutoff = ReadUInt32(header, 56);
                uint miniFatStart = ReadUInt32(header, 60);
                int miniFatSectorCount = checked((int)ReadUInt32(header, 64));
                uint firstDifat = ReadUInt32(header, 68);
                int difatSectorCount = checked((int)ReadUInt32(header, 72));
                ValidateAllocationTableCounts(
                    fatSectorCount,
                    difatSectorCount,
                    miniFatSectorCount,
                    physicalSectorCount,
                    sectorSize,
                    options.MaxTotalStreamBytes, options.PreserveResourceLimits);

                List<uint> fatSectorIds = ReadFatSectorIds(stream, basePosition, header, sectorSize,
                    physicalSectorCount, firstDifat, difatSectorCount,
                    fatSectorCount, cancellationToken);
                byte[] directoryBytes = ReadDirectoryStream(stream, basePosition, directoryStart, sectorSize,
                    physicalSectorCount, fatSectorIds,
                    options.MaxDirectoryEntries, cancellationToken, options.PreserveResourceLimits);
                List<DirectoryEntry> entries = ReadDirectoryEntries(directoryBytes, majorVersion,
                    options.MaxDirectoryEntries, cancellationToken, options.PreserveResourceLimits);
                DirectoryEntry? root = entries.FirstOrDefault(entry => entry.ObjectType == 5);
                if (root == null) throw new InvalidDataException("Compound file root directory entry is missing.");
                if (root.Size < 0
                    || root.Size > maximumPhysicalStreamBytes) {
                    throw new InvalidDataException("Compound file mini stream exceeds configured or physical bounds.");
                }
                CheckConfiguredSize(root.Size, options.MaxTotalStreamBytes, "MaxTotalStreamBytes", options.PreserveResourceLimits,
                    "Compound file mini stream exceeds configured or physical bounds.");

                IReadOnlyDictionary<int, string> streamPaths =
                    BuildCompoundEntryPaths(entries, cancellationToken);
                DirectoryEntry[] streamEntries = entries.Where(entry => entry.ObjectType == 2).ToArray();
                if (streamEntries.Length > options.MaxStreamCount) {
                    throw AdmissionFailure("MaxStreamCount", streamEntries.Length, options.MaxStreamCount, options.PreserveResourceLimits,
                        $"Compound stream count {streamEntries.Length} exceeds {options.MaxStreamCount}.");
                }
                long totalStreamBytes = 0;
                var externalStreams = new HashSet<int>();
                foreach (DirectoryEntry entry in streamEntries) {
                    cancellationToken.ThrowIfCancellationRequested();
                    string path = streamPaths.TryGetValue(entry.Index, out string? entryPath) ? entryPath : entry.Name;
                    bool isExternal = externalize(path, entry.Size);
                    cancellationToken.ThrowIfCancellationRequested();
                    if (isExternal) externalStreams.Add(entry.Index);
                    if (entry.Size < 0) throw new InvalidDataException($"Compound stream '{path}' has unsupported size {entry.Size}.");
                    ValidateRegularStreamPhysicalBounds(path, entry.Size, miniCutoff, maximumPhysicalStreamBytes);
                    CheckConfiguredSize(entry.Size, options.MaxStreamBytes, "MaxStreamBytes", options.PreserveResourceLimits,
                        $"Compound stream '{path}' has unsupported size {entry.Size}.", buffered: !isExternal);
                    // The caller's own limits come first: they name the option, and the total is often derived from them.
                    options.StreamSizeValidator?.Invoke(path, entry.Size);
                    totalStreamBytes = checked(totalStreamBytes + entry.Size);
                    if (totalStreamBytes > options.MaxTotalStreamBytes) {
                        throw AdmissionFailure("MaxTotalStreamBytes", totalStreamBytes, options.MaxTotalStreamBytes, options.PreserveResourceLimits,
                            $"Compound stream bytes exceed {options.MaxTotalStreamBytes}.");
                    }
                }

                var fatCache = new Dictionary<uint, byte[]>();
                uint[] miniFat = miniFatStart == EndOfChain || miniFatSectorCount == 0
                    ? Array.Empty<uint>()
                    : BytesToUInt32Array(ReadRegularChain(stream, basePosition, miniFatStart,
                        checked((long)miniFatSectorCount * sectorSize), sectorSize, physicalSectorCount,
                        fatSectorIds, fatCache, cancellationToken),
                        cancellationToken);
                List<uint> rootChain = root.StartSector == EndOfChain || root.Size == 0
                    ? new List<uint>()
                    : GetRegularSectorChain(stream, basePosition, root.StartSector, root.Size, sectorSize,
                        physicalSectorCount, fatSectorIds, fatCache,
                        cancellationToken);

                var streams = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
                foreach (DirectoryEntry entry in streamEntries) {
                    cancellationToken.ThrowIfCancellationRequested();
                    string path = streamPaths.TryGetValue(entry.Index, out string? entryPath) ? entryPath : entry.Name;
                    if (externalStreams.Contains(entry.Index)) {
                        using (Stream destination = openExternalDestination(path, entry.Size)) {
                            cancellationToken.ThrowIfCancellationRequested();
                            if (destination == null || !destination.CanWrite) {
                                throw new InvalidDataException("The external compound destination is not writable.");
                            }
                            CopyEntry(stream, destination, entry, miniCutoff, miniFat, rootChain, root.Size, basePosition,
                                sectorSize, physicalSectorCount, fatSectorIds,
                                fatCache, cancellationToken);
                        }
                        // Retain the property path so higher-level parsers can recognize an externally-backed value.
                        streams[path] = Array.Empty<byte>();
                    } else {
                        using (var destination = new MemoryStream(checked((int)entry.Size))) {
                            CopyEntry(stream, destination, entry, miniCutoff, miniFat, rootChain, root.Size, basePosition,
                                sectorSize, physicalSectorCount, fatSectorIds,
                                fatCache, cancellationToken);
                            streams[path] = destination.ToArray();
                        }
                    }
                    if (string.Equals(path, entry.Name, StringComparison.OrdinalIgnoreCase)) {
                        streams[entry.Name] = streams[path];
                    }
                }

                cancellationToken.ThrowIfCancellationRequested();
                compoundFile = new OfficeCompoundFile(streams,
                    BuildCompoundEntries(entries, cancellationToken),
                    CreateCompoundEntry(root, "Root Entry"));
                cancellationToken.ThrowIfCancellationRequested();
                return true;
            } catch (Exception exception) when (exception is IOException || exception is ArgumentException ||
                exception is InvalidDataException || exception is OverflowException ||
                exception is IndexOutOfRangeException || exception is NotSupportedException) {
                compoundFile = null;
                error = $"The OLE compound file could not be read selectively. {exception.Message}";
                return false;
            } finally {
                stream.Position = originalPosition;
            }
        }

        private static void CopyEntry(Stream input, Stream output, DirectoryEntry entry, uint miniCutoff,
            IReadOnlyList<uint> miniFat, IReadOnlyList<uint> rootChain, long rootSize, long basePosition, int sectorSize,
            int physicalSectorCount, IReadOnlyList<uint> fatSectorIds,
            IDictionary<uint, byte[]> fatCache,
            CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            if (entry.Size == 0) return;
            if (entry.Size < miniCutoff) {
                CopyMiniChain(input, output, entry.StartSector, entry.Size, miniFat, rootChain, rootSize,
                    basePosition, sectorSize, cancellationToken);
                return;
            }
            CopyRegularChain(input, output, entry.StartSector, entry.Size, basePosition, sectorSize,
                physicalSectorCount, fatSectorIds, fatCache,
                cancellationToken);
        }

        private static byte[] ReadRegularChain(Stream input, long basePosition, uint startSector, long size,
            int sectorSize, int physicalSectorCount, IReadOnlyList<uint> fatSectorIds,
            IDictionary<uint, byte[]> fatCache,
            CancellationToken cancellationToken, long startOffset = -1) {
            using (var output = new MemoryStream(checked((int)size))) {
                CopyRegularChain(input, output, startSector, size, basePosition, sectorSize,
                    physicalSectorCount, fatSectorIds, fatCache,
                    cancellationToken, startOffset);
                return output.ToArray();
            }
        }

        private static void CopyRegularChain(Stream input, Stream output, uint startSector, long size,
            long basePosition, int sectorSize, int physicalSectorCount, IReadOnlyList<uint> fatSectorIds,
            IDictionary<uint, byte[]> fatCache,
            CancellationToken cancellationToken, long startOffset = -1) {
            uint sector = startSector;
            long remaining = size;
            long pointer = startOffset;
            var visited = new HashSet<uint>();
            while (remaining > 0) {
                if (sector == EndOfChain || sector == FreeSect || sector >= physicalSectorCount ||
                    !visited.Add(sector)) {
                    const string message = "Compound sector chain is shorter than its declared stream size.";
                    throw pointer < 0 ? new InvalidDataException(message) : Corrupt(pointer, message);
                }
                byte[] bytes = ReadSector(input, basePosition, sector,
                    sectorSize, physicalSectorCount, cancellationToken);
                int write = (int)Math.Min(bytes.Length, remaining);
                output.Write(bytes, 0, write);
                remaining -= write;
                pointer = FatEntryOffset(sector, sectorSize, fatSectorIds);
                sector = ReadFatEntry(input, basePosition, sector, sectorSize, physicalSectorCount,
                    fatSectorIds, fatCache, cancellationToken);
            }
        }

        // startOffset is where startSector is stored, reported when the chain breaks at its first sector, or -1 when unknown.
        private static List<uint> GetRegularSectorChain(Stream input, long basePosition, uint startSector,
            long size, int sectorSize, int physicalSectorCount, IReadOnlyList<uint> fatSectorIds,
            IDictionary<uint, byte[]> fatCache,
            CancellationToken cancellationToken, long startOffset = -1) {
            int required = checked((int)((size + sectorSize - 1) / sectorSize));
            var result = new List<uint>(required);
            var visited = new HashSet<uint>();
            uint sector = startSector;
            long pointer = startOffset;
            while (result.Count < required) {
                if (sector == EndOfChain || sector == FreeSect || sector >= physicalSectorCount ||
                    !visited.Add(sector)) {
                    const string message = "Compound mini stream chain is shorter than its declared size.";
                    throw pointer < 0 ? new InvalidDataException(message) : Corrupt(pointer, message);
                }
                result.Add(sector);
                pointer = FatEntryOffset(sector, sectorSize, fatSectorIds);
                sector = ReadFatEntry(input, basePosition, sector, sectorSize, physicalSectorCount,
                    fatSectorIds, fatCache, cancellationToken);
            }
            return result;
        }

        private static void CopyMiniChain(Stream input, Stream output, uint startSector, long size,
            IReadOnlyList<uint> miniFat, IReadOnlyList<uint> rootChain,
            long rootSize, long basePosition, int sectorSize,
            CancellationToken cancellationToken) {
            uint miniSector = startSector;
            long remaining = size;
            var visited = new HashSet<uint>();
            while (remaining > 0) {
                if (miniSector == EndOfChain || miniSector == FreeSect || miniSector >= miniFat.Count ||
                    !visited.Add(miniSector)) {
                    throw new InvalidDataException("Compound mini-sector chain is shorter than its declared size.");
                }
                long miniOffset = checked((long)miniSector * MiniSectorSize);
                int write = checked((int)Math.Min(MiniSectorSize, remaining));
                if (miniOffset > rootSize - write) {
                    throw new InvalidDataException("Compound mini-sector points outside the declared root mini stream length.");
                }
                int rootSectorIndex = checked((int)(miniOffset / sectorSize));
                int offsetWithinSector = checked((int)(miniOffset % sectorSize));
                if (rootSectorIndex >= rootChain.Count || offsetWithinSector + MiniSectorSize > sectorSize) {
                    throw new InvalidDataException("Compound mini-sector points outside the root mini stream.");
                }
                long physicalOffset = checked(basePosition + ((long)rootChain[rootSectorIndex] + 1) * sectorSize +
                    offsetWithinSector);
                byte[] bytes = ReadAt(input, physicalOffset,
                    write, cancellationToken);
                output.Write(bytes, 0, write);
                remaining -= write;
                miniSector = miniFat[(int)miniSector];
            }
        }
    }
}
