using System.Text;

namespace OfficeIMO.Core.Internal.Cabinet;

/// <summary>Reads bounded, single-cabinet MS-CAB archives with uncompressed, MSZIP or LZX folders.</summary>
internal static partial class OfficeCabinetArchiveReader {
    /// <summary>Reads from the start of a seekable stream and restores its original position without closing it.</summary>
    /// <remarks><c>unflaggedUtf8Names</c> accepts non-ASCII names without <c>_A_NAME_IS_UTF</c> when they decode as strict
    /// UTF-8. Use it only for producers known to write UTF-8 names without the attribute, such as OneNote packages;
    /// general CAB tools decode such names in a legacy code page.</remarks>
    internal static IReadOnlyList<OfficeCabinetEntry> Read(Stream stream, long? maxInputBytes,
        long maxExpandedBytes, long maxEntryBytes, int maxEntries, CancellationToken cancellationToken = default,
        Func<string, bool>? entryFilter = null, OfficeCabinetWorkBudget? workBudget = null, bool unflaggedUtf8Names = false) =>
        Read(stream, maxInputBytes, maxExpandedBytes, maxEntryBytes, maxEntries, out _, cancellationToken, entryFilter,
            workBudget, null, unflaggedUtf8Names);

    /// <summary>Also returns all validated decoded folder bytes, including unselected members and folder gaps.</summary>
    internal static IReadOnlyList<OfficeCabinetEntry> Read(Stream stream, long? maxInputBytes,
        long maxExpandedBytes, long maxEntryBytes, int maxEntries, out long expandedBytes,
        CancellationToken cancellationToken = default, Func<string, bool>? entryFilter = null,
        OfficeCabinetWorkBudget? workBudget = null) =>
        Read(stream, maxInputBytes, maxExpandedBytes, maxEntryBytes, maxEntries, out expandedBytes,
            cancellationToken, entryFilter, workBudget, null);

    /// <summary>Validates every CFFILE name and length before applying selection, without retaining excluded payloads.</summary>
    internal static IReadOnlyList<OfficeCabinetEntry> Read(Stream stream, long? maxInputBytes,
        long maxExpandedBytes, long maxEntryBytes, int maxEntries, out long expandedBytes,
        CancellationToken cancellationToken, Func<string, bool>? entryFilter,
        OfficeCabinetWorkBudget? workBudget, Action<string, long>? entryValidator, bool unflaggedUtf8Names = false) {
        expandedBytes = 0;
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanRead) throw new ArgumentException("The CAB stream must be readable.", nameof(stream));
        if (!stream.CanSeek) throw new ArgumentException("The CAB stream must be seekable.", nameof(stream));
        ValidateLimits(maxExpandedBytes, maxEntryBytes, maxEntries);
        if (maxInputBytes.HasValue && maxInputBytes.Value < 1) throw new ArgumentOutOfRangeException(nameof(maxInputBytes));
        cancellationToken.ThrowIfCancellationRequested();
        long length = stream.Length;
        if (length > int.MaxValue || (maxInputBytes.HasValue && length > maxInputBytes.Value)) {
            throw new OfficeCabinetException("CAB_INPUT_LIMIT", "The CAB archive exceeds the configured input or managed buffer limit.");
        }
        long originalPosition = stream.Position;
        try {
            stream.Position = 0;
            var data = new byte[(int)length];
            int offset = 0;
            while (offset < data.Length) {
                cancellationToken.ThrowIfCancellationRequested();
                int read = stream.Read(data, offset, Math.Min(data.Length - offset, 65536));
                if (read == 0) throw new OfficeCabinetException("CAB_TRUNCATED", "The CAB stream ended unexpectedly.", offset);
                offset += read;
            }
            return Read(data, maxExpandedBytes, maxEntryBytes, maxEntries, out expandedBytes,
                cancellationToken, entryFilter, workBudget, entryValidator, unflaggedUtf8Names);
        } finally {
            stream.Position = originalPosition;
        }
    }

    /// <summary>Validates all members and folder data; a filter only controls which decoded members are retained.</summary>
    /// <remarks><c>unflaggedUtf8Names</c> accepts non-ASCII names without <c>_A_NAME_IS_UTF</c> when they decode as strict UTF-8.</remarks>
    internal static IReadOnlyList<OfficeCabinetEntry> Read(byte[] data, long maxExpandedBytes,
        long maxEntryBytes, int maxEntries, CancellationToken cancellationToken = default,
        Func<string, bool>? entryFilter = null, OfficeCabinetWorkBudget? workBudget = null, bool unflaggedUtf8Names = false) =>
        Read(data, maxExpandedBytes, maxEntryBytes, maxEntries, out _, cancellationToken, entryFilter, workBudget,
            null, unflaggedUtf8Names);

    internal static IReadOnlyList<OfficeCabinetEntry> Read(byte[] data, long maxExpandedBytes,
        long maxEntryBytes, int maxEntries, out long expandedBytes, CancellationToken cancellationToken = default,
        Func<string, bool>? entryFilter = null, OfficeCabinetWorkBudget? workBudget = null) =>
        Read(data, maxExpandedBytes, maxEntryBytes, maxEntries, out expandedBytes,
            cancellationToken, entryFilter, workBudget, null, false);

    private static IReadOnlyList<OfficeCabinetEntry> Read(byte[] data, long maxExpandedBytes,
        long maxEntryBytes, int maxEntries, out long expandedBytes, CancellationToken cancellationToken,
        Func<string, bool>? entryFilter, OfficeCabinetWorkBudget? workBudget, Action<string, long>? entryValidator,
        bool unflaggedUtf8Names) {
        expandedBytes = 0;
        ArgumentNullException.ThrowIfNull(data);
        ValidateLimits(maxExpandedBytes, maxEntryBytes, maxEntries);
        cancellationToken.ThrowIfCancellationRequested();
        return new Reader(data, maxExpandedBytes, maxEntryBytes, maxEntries,
            cancellationToken, workBudget ?? new OfficeCabinetWorkBudget()) { UnflaggedUtf8Names = unflaggedUtf8Names }
            .Read(entryFilter, entryValidator, out expandedBytes);
    }

    private static void ValidateLimits(long maxExpandedBytes, long maxEntryBytes, int maxEntries) {
        ArgumentOutOfRangeException.ThrowIfNegative(maxExpandedBytes);
        ArgumentOutOfRangeException.ThrowIfLessThan(maxEntryBytes, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(maxEntries, 1);
    }

    private sealed partial class Reader {
        private readonly byte[] _data;
        private readonly long _maxExpandedBytes;
        private readonly long _maxEntryBytes;
        private readonly int _maxEntries;
        private readonly CancellationToken _cancellationToken;
        private readonly OfficeCabinetWorkBudget _workBudget;
        internal int _length;

        /// <summary>Decodes unflagged non-ASCII names as strict UTF-8 instead of rejecting them.</summary>
        internal bool UnflaggedUtf8Names { get; init; }

        internal Reader(byte[] data, long maxExpandedBytes, long maxEntryBytes, int maxEntries,
            CancellationToken cancellationToken, OfficeCabinetWorkBudget workBudget) {
            _data = data;
            _length = data.Length;
            _maxExpandedBytes = maxExpandedBytes;
            _maxEntryBytes = maxEntryBytes;
            _maxEntries = maxEntries;
            _cancellationToken = cancellationToken;
            _workBudget = workBudget;
        }

        internal IReadOnlyList<OfficeCabinetEntry> Read(Func<string, bool>? entryFilter,
            Action<string, long>? entryValidator, out long expandedBytes) {
            expandedBytes = 0;
            Directory directory = ReadDirectory();
            FolderHeader[] folders = directory.Folders;
            FileHeader[] files = directory.Files;
            int dataReserve = directory.DataReserve;
            int fileTableEnd = directory.FileTableEnd;
            var folderMembers = new List<int>?[folders.Length];
            var selected = new bool[files.Length];
            long selectedBytes = 0;
            for (int index = 0; index < files.Length; index++) {
                _cancellationToken.ThrowIfCancellationRequested();
                FileHeader file = files[index];
                (folderMembers[file.FolderIndex] ?? (folderMembers[file.FolderIndex] = new List<int>())).Add(index);
                entryValidator?.Invoke(file.Name, file.Length);
                selected[index] = entryFilter == null || entryFilter(file.Name);
                if (selected[index]) selectedBytes = checked(selectedBytes + file.Length);
            }
            _workBudget.Select(selectedBytes);
            var decodedEntries = new OfficeCabinetEntry?[files.Length];
            for (int folderIndex = 0; folderIndex < folders.Length; folderIndex++) {
                _cancellationToken.ThrowIfCancellationRequested();
                FolderHeader folder = folders[folderIndex];
                if (folder.DataOffset < fileTableEnd) throw Error("CAB_DATA_OFFSET", "CAB folder data overlaps the file table.");
                FolderData frames = ReadFolderFrames(folder, dataReserve, _maxExpandedBytes - expandedBytes);
                expandedBytes += frames.ExpandedBytes;
                var selectedFiles = new List<FileHeader>();
                var selectedIndexes = new List<int>();
                List<int>? memberIndexes = folderMembers[folderIndex];
                if (memberIndexes != null) foreach (int index in memberIndexes) {
                    _cancellationToken.ThrowIfCancellationRequested();
                    FileHeader file = files[index];
                    if ((long)file.FolderOffset + file.Length > frames.ExpandedBytes) throw Error("CAB_ENTRY_RANGE", "A CAB entry extends past its folder.");
                    if (selected[index]) { selectedFiles.Add(file); selectedIndexes.Add(index); }
                }
                // Even an entirely excluded folder is decoded and verified, without retaining its expansion.
                byte[][] payloads = ReadFolderMembers(frames, selectedFiles, _cancellationToken);
                for (int index = 0; index < payloads.Length; index++)
                    decodedEntries[selectedIndexes[index]] = new OfficeCabinetEntry(selectedFiles[index].Name, payloads[index],
                        selectedFiles[index].Timestamp);
            }
            var entries = new List<OfficeCabinetEntry>(files.Length);
            foreach (OfficeCabinetEntry? entry in decodedEntries) if (entry != null) entries.Add(entry);
            return entries.AsReadOnly();
        }

        private FolderData ReadFolderFrames(FolderHeader folder, int dataReserve, long maxExpandedBytes) {
            if (folder.DataOffset > int.MaxValue) throw Error("CAB_DATA_OFFSET", "The CAB folder data offset is too large.");
            int offset = (int)folder.DataOffset;
            Ensure(offset, 0, "CAB folder data");
            ushort method = (ushort)(folder.Compression & 0x000F);
            string? unsupported = CompressionDiagnostic(folder.Compression);
            if (unsupported != null) throw Error(unsupported, unsupported == "CAB_LZX_WINDOW"
                ? "The CAB uses an unsupported LZX window size."
                : "The CAB compression method or parameters are unsupported; Quantum is not supported.");
            var blocks = new FramePayload[folder.BlockCount];
            long total = 0;
            for (int index = 0; index < blocks.Length; index++) {
                _cancellationToken.ThrowIfCancellationRequested();
                Ensure(offset, 8 + dataReserve, "CFDATA");
                uint checksum = UInt32(offset);
                int compressedLength = UInt16(offset + 4);
                int expandedLength = UInt16(offset + 6);
                int dataOffset = offset + 8 + dataReserve;
                Ensure(dataOffset, compressedLength, "CFDATA payload");
                ValidateFrame(dataOffset, compressedLength, expandedLength, method);
                if (expandedLength > maxExpandedBytes - total) {
                    throw Error("CAB_EXPANDED_LIMIT", "The expanded CAB folder exceeds the configured size or managed buffer limit.");
                }
                if (total + expandedLength > int.MaxValue) throw Error("CAB_FOLDER_BUFFER_LIMIT", "The expanded CAB folder exceeds the managed buffer limit.");
                // Charge every validated CFDATA record, including repeated folder offsets,
                // unselected members and gaps. MSZIP replays prior history for each new frame.
                int dictionaryLength = method == 1 ? (int)Math.Min(total, OfficeMsZipDecoder.WindowBytes) : 0;
                _workBudget.ConsumeFrame(compressedLength, expandedLength, dataReserve, dictionaryLength, offset);
                new CabinetPiece(_data, offset, dataReserve, compressedLength, checksum).Verify();
                blocks[index] = new FramePayload(_data, dataOffset, compressedLength, expandedLength);
                total += expandedLength;
                offset = dataOffset + compressedLength;
            }

            return new FolderData(blocks, total, folder.Compression);
        }

        /// <summary>Checks cheap intrinsic frame facts without decoding or checksumming the payload.</summary>
        internal void ValidateFrame(int dataOffset, int compressedLength, int expandedLength, int method) {
            if (expandedLength > OfficeMsZipDecoder.WindowBytes) throw Error("CAB_BLOCK_SIZE", "A CAB frame exceeds the 32 KiB expanded size limit.");
            if (expandedLength == 0) throw Error("CAB_MULTIPART", "Split CFDATA records are not supported.");
            if (method == 0 && compressedLength != expandedLength) throw Error("CAB_UNCOMPRESSED", "An uncompressed CAB block has inconsistent sizes.");
            if (method == 1 && (compressedLength < 2 || compressedLength > OfficeMsZipDecoder.MaximumCompressedBytes ||
                _data[dataOffset] != 0x43 || _data[dataOffset + 1] != 0x4B)) {
                throw Error("CAB_MSZIP_HEADER", "The CAB contains an invalid MSZIP frame header or size.", dataOffset);
            }
        }

        private string ReadCString(int offset, bool utf8, out int nextOffset) {
            int end = offset;
            while (end < _length && _data[end] != 0) {
                _cancellationToken.ThrowIfCancellationRequested();
                if (end - offset == 256) throw Error("CAB_STRING", "A CAB member name exceeds 256 encoded bytes.", offset);
                end++;
            }
            if (end >= _length) throw Error("CAB_STRING", "A CAB string is not null-terminated.", offset);
            if (end == offset) throw Error("CAB_STRING", "A CAB member name must contain between 1 and 256 encoded bytes.", offset);
            nextOffset = end + 1;
            if (utf8) {
                try { return new UTF8Encoding(false, true).GetString(_data, offset, end - offset); }
                catch (DecoderFallbackException exception) { throw new OfficeCabinetException("CAB_STRING", "A CAB member name contains invalid UTF-8.", offset, exception); }
            }
            var characters = new char[end - offset];
            for (int index = 0; index < characters.Length; index++) {
                byte value = _data[offset + index];
                if (value > 0x7F) return ReadUnflaggedName(offset, end);
                characters[index] = (char)value;
            }
            return new string(characters);
        }

        private string ReadUnflaggedName(int offset, int end) {
            if (UnflaggedUtf8Names) {
                try { return new UTF8Encoding(false, true).GetString(_data, offset, end - offset); }
                catch (DecoderFallbackException exception) {
                    throw new OfficeCabinetException("CAB_NAME_ENCODING", "A CAB member name without the UTF-8 name attribute is neither ASCII nor valid UTF-8; locale-dependent name encodings are not supported.", offset, exception);
                }
            }
            throw Error("CAB_NAME_ENCODING", "CAB member names with non-ASCII bytes require the UTF-8 name attribute; locale-dependent name encodings are not supported.", offset);
        }

        internal void Ensure(int offset, int count, string structure) {
            if (offset < 0 || count < 0 || offset > _length - count) {
                throw Error("CAB_TRUNCATED", "The CAB archive ended inside " + structure + ".", offset);
            }
        }

        internal ushort UInt16(int offset) {
            Ensure(offset, 2, "integer");
            return (ushort)(_data[offset] | (_data[offset + 1] << 8));
        }

        internal uint UInt32(int offset) {
            Ensure(offset, 4, "integer");
            return (uint)(_data[offset] | (_data[offset + 1] << 8) | (_data[offset + 2] << 16) | (_data[offset + 3] << 24));
        }

    }

    private static OfficeCabinetException Error(string code, string message, long? offset = null) => new OfficeCabinetException(code, message, offset);

    internal readonly struct FolderHeader {
        internal FolderHeader(uint dataOffset, ushort blockCount, ushort compression) {
            DataOffset = dataOffset; BlockCount = blockCount; Compression = compression;
        }
        internal uint DataOffset { get; }
        internal ushort BlockCount { get; }
        internal ushort Compression { get; }
    }

    internal readonly struct FileHeader {
        internal FileHeader(uint length, uint folderOffset, ushort folderIndex, string name, uint timestamp, ushort attributes) {
            Length = length; FolderOffset = folderOffset; FolderIndex = folderIndex; Name = name;
            Timestamp = timestamp; Attributes = attributes;
        }
        internal uint Length { get; }
        internal uint FolderOffset { get; }
        internal ushort FolderIndex { get; }
        internal string Name { get; }
        internal uint Timestamp { get; }
        internal ushort Attributes { get; }

        internal bool HasSameContinuationIdentity(FileHeader other) =>
            Length == other.Length && FolderOffset == other.FolderOffset && Timestamp == other.Timestamp &&
            Attributes == other.Attributes && string.Equals(Name, other.Name, StringComparison.Ordinal);
    }

}
