using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives;

/// <summary>Reads the members of a ZIP in stored order without seeking.</summary>
/// <remarks>A local header is only a claim until the central directory confirms it, so its values are used to find the next member and
/// to check this one, and all of them are compared with the directory at the end. A member is read only where its end is certain:
/// at the size its header declares, or at the end of a Deflate stream that a data descriptor confirms (APPNOTE 4.3.9 and 4.4.4).
/// Members follow each other without a gap, and the directory follows the last one.</remarks>
internal sealed class ZipForwardReader : IDisposable {
    private const uint LocalHeader = 0x04034b50, DirectoryHeader = 0x02014b50, DescriptorSignature = 0x08074b50;
    private const int LocalHeaderBytes = 30, LargestDescriptor = 24;
    // The end record and the longest comment that can follow it.
    private const int EndRecordReach = 22 + ushort.MaxValue;

    private readonly ArchiveForwardStream _input;
    private readonly ArchiveLimits _limits;
    private readonly Capture _capture;
    private readonly List<Seen> _seen = new();
    private OfficeArchiveSafety.ZipCentralDirectoryRecord _record;
    private ArchiveEntry? _entry;
    private byte[] _header = Array.Empty<byte>();
    private long _start, _end, _declared, _read, _work;

    internal ZipForwardReader(ArchiveForwardStream input, ArchiveLimits limits) {
        _input = input; _limits = limits;
        _capture = new Capture(input);
        input.KeepHistory(EndRecordReach);
    }

    /// <summary>Whether the central directory was read and agrees with every member.</summary>
    internal bool DirectoryChecked { get; private set; }

    internal static bool StartsMember(byte[] prefix, int length) => length >= 4 && ArchiveLittleEndian.Read32(prefix, 0) == LocalHeader;

    /// <summary>Moves to the next member. At the end it checks the directory and returns null.</summary>
    internal ArchiveEntry? Next(CancellationToken token) {
        try {
            token.ThrowIfCancellationRequested();
            if (!_input.TrySkipTo(_end, token)) throw ArchiveCorruption.At(_start, "A ZIP member is truncated");
            _entry = null;
            _start = _input.Position;
            var signature = new byte[4];
            int length = Fill(signature, 0, 4, token);
            if (length == 4 && ArchiveLittleEndian.Read32(signature, 0) == LocalHeader) return ReadMember(signature, token);
            if (length < 4) throw ArchiveCorruption.At(_start, "The ZIP ends before its central directory");
            if (ArchiveLittleEndian.Read32(signature, 0) != DirectoryHeader)
                throw new NotSupportedException($"The ZIP has data after a member that its header does not describe (byte {_start}). Read it without ReadZipForward.");
            _input.Unread(signature, 0, 4);
            CheckDirectory(token);
            return null;
        } catch (InvalidDataException error) { throw ArchiveCorruption.From(error); }
    }

    private ArchiveEntry ReadMember(byte[] signature, CancellationToken token) {
        if (_seen.Count == _limits.Entries) throw ArchiveLimits.Exceeded(nameof(ArchiveReaderOptions.MaxEntryCount), _limits.Entries);
        _limits.Operation.AdmitEntries(1);
        var fields = new byte[LocalHeaderBytes];
        Buffer.BlockCopy(signature, 0, fields, 0, 4);
        Require(fields, 4, token);
        int nameLength = ArchiveLittleEndian.Read16(fields, 26), extraLength = ArchiveLittleEndian.Read16(fields, 28);
        _header = new byte[LocalHeaderBytes + nameLength + extraLength];
        Buffer.BlockCopy(fields, 0, _header, 0, LocalHeaderBytes);
        Require(_header, LocalHeaderBytes, token);
        byte[] name = _header.AsSpan(LocalHeaderBytes, nameLength).ToArray(), extra = _header.AsSpan(LocalHeaderBytes + nameLength).ToArray();
        ushort flags = ArchiveLittleEndian.Read16(fields, 6), method = ArchiveLittleEndian.Read16(fields, 8);
        uint checksum = ArchiveLittleEndian.Read32(fields, 14);
        if ((flags & 0x2000) != 0) throw new NotSupportedException("The ZIP encrypts its directory and masks its local headers, which is unsupported.");
        if (!OfficeArchiveSafety.TryResolveZipLocalSizes(ArchiveLittleEndian.Read32(fields, 18), ArchiveLittleEndian.Read32(fields, 22), extra,
            out long packed, out long plain, out bool wide))
            throw ArchiveCorruption.At(_start, "ZIP local extra fields are malformed or lack a ZIP64 size");
        string path = ArchiveZipNames.Decode(name, flags, _limits.ZipLegacyCodePage, "name", extra);
        long payload = _input.Position;
        _capture.Begin(_header);
        bool descriptor = (flags & 8) != 0, wideDescriptor = false;
        if (descriptor) {
            // The descriptor holds the real values, whatever the header says.
            (packed, plain) = MeasurePayload(path, flags, method, token);
            // Measuring passes over the content of a stored block without reading it.
            if (!_capture.FillTo(_header.Length + packed, token)) throw ArchiveCorruption.At(_start, "A ZIP member is truncated");
            byte[] following = _capture.TakeAfter(_header.Length + packed);
            _input.Unread(following, 0, following.Length);
            checksum = ReadDescriptor(path, packed, plain, wide, out wideDescriptor, token);
            _end = _input.Position;
        } else {
            if (packed > long.MaxValue - payload) throw ArchiveCorruption.At(_start, "A ZIP member exceeds the archive");
            _end = payload + packed;
        }
        _record = new OfficeArchiveSafety.ZipCentralDirectoryRecord(flags, method, checksum, packed, plain, name, localHeaderOffset: 0,
            payloadUpperBound: _header.Length + (_end - payload), usesZip64: wide, dosTime: ArchiveLittleEndian.Read16(fields, 10),
            dosDate: ArchiveLittleEndian.Read16(fields, 12), centralExtra: extra, usesZip64Sizes: wide);
        if (!_limits.DeferSizeLimitsUntilRead) {
            _limits.CheckEntry(plain);
            ArchiveLimits.Add(ref _declared, plain, _limits.Expanded, nameof(ArchiveReaderOptions.MaxExpandedBytes));
        }
        ArchiveDiagnostic? problem = ZipEncryption.Inspect(_record, out ZipMemberScheme scheme, allowReadOnlyMethods: true);
        _seen.Add(new Seen(_start, path, name, flags, method, checksum, packed, plain, scheme, problem?.Code, descriptor && !wideDescriptor));
        return _entry = ArchiveReader.ZipEntry(_seen.Count - 1, path, _record, _limits);
    }

    // Only Deflate marks its own end in a way this reader measures. A stored member has none, so a descriptor found by searching
    // could just as well be part of its content.
    private (long Packed, long Plain) MeasurePayload(string path, ushort flags, ushort method, CancellationToken token) {
        if (method == 0 && (flags & 1) == 0 && ZipArchiveContent.IsDirectory(path)) return (0, 0);
        if (method != 8 || (flags & 1) != 0)
            throw new NotSupportedException($"ZIP member '{path}' gives its size only after its content, and only unencrypted Deflate content shows where it ends. Read the archive without ReadZipForward.");
        // The content may take this much work, and decode to this many bytes.
        long work = _limits.DecompressionWork.MaxBytes - _work, shared = _limits.Operation.RemainingWorkBytes, output = long.MaxValue;
        bool ownWork = work <= shared, wholeArchive = false;
        if (!_limits.DeferSizeLimitsUntilRead) {
            wholeArchive = _limits.Expanded - _declared <= _limits.Entry;
            output = wholeArchive ? _limits.Expanded - _declared : _limits.Entry;
        }
        _capture.Position = _header.Length;
        long packed = 0, plain = 0;
        bool charged = false;
        try {
            bool valid = OfficeDeflateStreamValidator.TryMeasure(_capture, long.MaxValue, output, Math.Min(work, shared), out packed, out plain,
                out bool tooLong, out bool tooMuchWork, token);
            if (tooLong) {
                throw wholeArchive ? ArchiveLimits.Exceeded(nameof(ArchiveReaderOptions.MaxExpandedBytes), _limits.Expanded)
                    : ArchiveLimits.Exceeded(nameof(ArchiveReaderOptions.MaxEntryBytes), _limits.Entry);
            }
            if (tooMuchWork) {
                throw ownWork ? ArchiveLimits.Exceeded(nameof(ArchiveReaderOptions.MaxDecompressionWorkBytes), _limits.DecompressionWork.MaxBytes)
                    : ArchiveLimits.Exceeded("Operation.MaxDecompressionWorkBytes", _limits.Operation.WorkLimitBytes);
            }
            if (!valid) throw ArchiveCorruption.At(_start, $"The Deflate data of ZIP member '{path}' is invalid or truncated");
            _limits.Operation.Decode(0, packed + plain);
            _work += packed + plain;
            charged = true;
            return (packed, plain);
        } finally {
            // A refused, damaged or cancelled member took its work too, and the caller can go on with the same operation budget.
            if (!charged) {
                _work += Math.Min(packed + plain, work);
                _limits.Operation.Spend(packed + plain);
            }
        }
    }

    // The signature is optional and the sizes have 32 or 64 bits, so a layout counts only when its sizes are the measured ones and
    // another record starts right after it.
    private uint ReadDescriptor(string path, long packed, long plain, bool wideRequired, out bool wide, CancellationToken token) {
        var bytes = new byte[LargestDescriptor + 4];
        int available = Fill(bytes, 0, bytes.Length, token), found = 0, length = 0;
        uint checksum = 0;
        wide = false;
        foreach (int start in new[] { 0, 4 }) {
            if (start == 4 && ArchiveLittleEndian.Read32(bytes, 0) != DescriptorSignature) continue;
            foreach (bool candidate in new[] { false, true }) {
                int end = start + (candidate ? 20 : 12);
                if (wideRequired && !candidate || end + 4 > available) continue;
                bool sizes = candidate
                    ? ArchiveLittleEndian.Read64(bytes, start + 4) == (ulong)packed && ArchiveLittleEndian.Read64(bytes, start + 12) == (ulong)plain
                    : ArchiveLittleEndian.Read32(bytes, start + 4) == packed && ArchiveLittleEndian.Read32(bytes, start + 8) == plain;
                if (!sizes || ArchiveLittleEndian.Read32(bytes, end) is not (LocalHeader or DirectoryHeader)) continue;
                found++; length = end; wide = candidate; checksum = ArchiveLittleEndian.Read32(bytes, start);
            }
        }
        if (found != 1)
            throw ArchiveCorruption.At(_start, $"The data descriptor of ZIP member '{path}' is missing, ambiguous or disagrees with its content");
        _capture.Append(bytes, length);
        _input.Unread(bytes, length, available - length);
        return checksum;
    }

    /// <summary>Checks the current member's whole content and returns it, as a reader over a stored archive does.</summary>
    internal Stream OpenRead(CancellationToken token) {
        ArchiveEntry entry = _entry!;
        try {
            token.ThrowIfCancellationRequested();
            if (entry.Diagnostic != null && entry.Diagnostic.Code != ZipArchiveContent.PasswordRequired)
                throw new NotSupportedException(entry.Diagnostic.Code + ": " + entry.Diagnostic.Message);
            _limits.CheckEntry(entry.Length);
            ArchiveLimits.Check(entry.Length, _limits.Expanded - _read, nameof(ArchiveReaderOptions.MaxExpandedBytes));
            // What is refused in any case is refused before the content is read. The ratio needs the input, unless none could be enough.
            ZipArchiveContent.CheckCharge(_record, _limits, _work, checksRatio: _limits.Operation.MissingInput(entry.Length) > _input.AllowedInput);
            if (!_capture.FillTo(_record.PayloadUpperBound, token)) throw ArchiveCorruption.Create("A ZIP member is truncated.");
            AdmitInputForRatio(entry.Length, token);
            ZipArchiveContent.Charge(_record, _limits, ref _work);
            ArchiveLimits.Add(ref _read, entry.Length, _limits.Expanded, nameof(ArchiveReaderOptions.MaxExpandedBytes));
            Stream source = _capture.Content;
            if (entry.Length <= ArchiveSpillStream.DefaultMemoryLimit || entry.Length > _limits.TemporaryBytes)
                return new ArchiveMemberContent(ZipArchiveContent.ReadVerified(source, _record, _limits, entry.RawName, ref _work, token));
            Stream content = ArchiveTemporaryFile.Create();
            try {
                ZipArchiveContent.CopyVerified(source, _record, _limits, entry.RawName, content, ref _work, token);
                if (content.Length != entry.Length) throw ArchiveCorruption.Create("Member length differs from its declared complete size.");
                content.Position = 0;
                return new ArchiveReadOnlyStream(content);
            } catch { content.Dispose(); throw; }
        } catch (InvalidDataException error) {
            throw ArchiveCorruption.Rebase(ArchiveCorruption.From(error), _start);
        } catch (OfficeInvalidFileException error) when (error.Offset != null) {
            throw ArchiveCorruption.Rebase(error, _start);
        }
    }

    // The ratio limit covers the whole archive, and what follows a member can make up for it. So input is read ahead only while the
    // member exceeds the ratio, and not at all when no input within the limits would be enough.
    private void AdmitInputForRatio(long expanded, CancellationToken token) {
        long missing;
        while ((missing = _limits.Operation.MissingInput(expanded)) > 0 && missing <= _input.AllowedInput && _input.ReadAhead(missing, token)) { }
    }

    /// <summary>Reads the directory with the rules of a stored archive and compares it with the members already returned.</summary>
    private void CheckDirectory(CancellationToken token) {
        long directory = _input.Position;
        byte[] before = _input.ReadHistory();
        using var tail = new ArchiveSpillStream();
        tail.Write(before, 0, before.Length);
        var buffer = new byte[81920];
        int read;
        while ((read = _input.Read(buffer, 0, buffer.Length)) > 0) {
            token.ThrowIfCancellationRequested();
            tail.Write(buffer, 0, read);
        }
        using var archive = new TailView(tail, directory - before.Length);
        var records = new List<OfficeArchiveSafety.ZipCentralDirectoryRecord>();
        ZipArchiveContent.RequireDirectory(OfficeArchiveSafety.ScanZipCentralDirectoryForExtraction(archive, archive.Length, _limits.Entries, records, token), _limits);
        if (records.Count > 0 && records.Min(record => record.CentralHeaderOffset) != directory)
            throw ArchiveCorruption.At(directory, "The ZIP end record points to another directory than the one after the last member");
        records.Sort((left, right) => left.LocalHeaderOffset.CompareTo(right.LocalHeaderOffset));
        string? link = null;
        for (int index = 0; index < Math.Max(records.Count, _seen.Count); index++) {
            token.ThrowIfCancellationRequested();
            if (index == records.Count || index < _seen.Count && records[index].LocalHeaderOffset > _seen[index].Offset)
                throw ArchiveCorruption.At(_seen[index].Offset, $"The ZIP directory does not list member '{_seen[index].Path}'");
            var record = records[index];
            if (index == _seen.Count || record.LocalHeaderOffset < _seen[index].Offset)
                throw ArchiveCorruption.At(record.CentralHeaderOffset, "The ZIP directory lists a member that is not at its place, or lists one twice");
            _seen[index].Compare(record, _limits);
            if (ZipArchiveContent.IsSymbolicLink(record)) link ??= _seen[index].Path;
        }
        if (link != null)
            throw new NotSupportedException($"ZIP member '{link}' is a symbolic link, which only the directory records, but it was read as a file. Read the archive without ReadZipForward.");
        DirectoryChecked = true;
    }

    private void Require(byte[] buffer, int start, CancellationToken token) {
        if (Fill(buffer, start, buffer.Length, token) != buffer.Length) throw ArchiveCorruption.At(_start, "A ZIP local header is truncated");
    }

    private int Fill(byte[] buffer, int start, int end, CancellationToken token) {
        int length = start;
        while (length < end) {
            token.ThrowIfCancellationRequested();
            int read = _input.Read(buffer, length, end - length);
            if (read == 0) break;
            length += read;
        }
        return length;
    }

    public void Dispose() {
        _capture.Dispose();
        _input.Dispose();
    }

    /// <summary>What a member's local record said, kept until the directory can confirm it.</summary>
    private sealed record Seen(long Offset, string Path, byte[] Name, ushort Flags, ushort Method, uint Checksum, long Packed, long Plain,
        ZipMemberScheme Scheme, string? Problem, bool NarrowDescriptor) {
        internal void Compare(OfficeArchiveSafety.ZipCentralDirectoryRecord record, ArchiveLimits limits) {
            // As in a stored archive, only the UTF-8 flag of an ASCII name may differ.
            bool flags = record.Flags == Flags || (record.Flags ^ Flags) == 0x0800 && OfficeArchiveSafety.IsAscii(Name);
            string? problem = ZipEncryption.Inspect(record, out ZipMemberScheme scheme, allowReadOnlyMethods: true)?.Code;
            if (!flags || record.CompressionMethod != Method || record.Crc32 != Checksum || record.CompressedSize != Packed
                || record.UncompressedSize != Plain || !record.NameBytes.AsSpan().SequenceEqual(Name)
                || ArchiveZipNames.Decode(record, limits.ZipLegacyCodePage) != Path || problem != Problem || !scheme.Equals(Scheme)
                || NarrowDescriptor && record.UsesZip64Sizes)
                throw ArchiveCorruption.At(Offset, $"The ZIP directory disagrees with the header of member '{Path}'");
        }
    }

    /// <summary>One member's header, payload and descriptor, taken from the input as far as something asks for them. Kept in memory
    /// up to 8 MiB, then in a private temporary file.</summary>
    private sealed class Capture : Stream {
        // Reads start small, so that a small member does not take much of the next ones, which have to be put back.
        private const int FirstRead = 4096;
        private readonly ArchiveForwardStream _input;
        private readonly byte[] _buffer = new byte[81920];
        private Stream _content = new MemoryStream();
        private long _position;
        private int _next = FirstRead;

        internal Capture(ArchiveForwardStream input) => _input = input;

        internal Stream Content => _content;

        internal void Begin(byte[] header) {
            if (_content is MemoryStream) _content.SetLength(0);
            else {
                _content.Dispose();
                _content = new MemoryStream();
            }
            _position = 0; _next = FirstRead;
            Append(header, header.Length);
        }

        internal void Append(byte[] bytes, int count) {
            if (_content is MemoryStream memory && memory.Length + count > ArchiveSpillStream.DefaultMemoryLimit) {
                Stream file = ArchiveTemporaryFile.Create();
                try { memory.WriteTo(file); } catch { file.Dispose(); throw; }
                memory.Dispose();
                _content = file;
            }
            _content.Position = _content.Length;
            _content.Write(bytes, 0, count);
        }

        /// <summary>Takes input until <paramref name="length"/> bytes are held. Returns false when it ends first.</summary>
        internal bool FillTo(long length, CancellationToken token) {
            while (_content.Length < length) {
                token.ThrowIfCancellationRequested();
                if (Take((int)Math.Min(_buffer.Length, length - _content.Length)) == 0) return false;
            }
            return true;
        }

        /// <summary>Removes and returns the bytes after <paramref name="length"/>, which belong to what follows the member.</summary>
        internal byte[] TakeAfter(long length) {
            var bytes = new byte[(int)(_content.Length - length)];
            _content.Position = length;
            for (int offset = 0; offset < bytes.Length;) {
                int read = _content.Read(bytes, offset, bytes.Length - offset);
                if (read == 0) throw new EndOfStreamException();
                offset += read;
            }
            _content.SetLength(length);
            return bytes;
        }

        private int Take(int count) {
            int read = _input.Read(_buffer, 0, count);
            if (read > 0) Append(_buffer, read);
            return read;
        }

        public override bool CanRead => true;
        public override bool CanSeek => true;
        public override bool CanWrite => false;
        // The end is not known yet; reading reports it.
        public override long Length => long.MaxValue;
        public override long Position { get => _position; set => _position = value; }
        public override int Read(byte[] buffer, int offset, int count) {
            while (_position >= _content.Length) {
                // Never more than asked for, because the caller stops at a limit.
                if (Take((int)Math.Min(_next, _position - _content.Length + count)) == 0) return 0;
                _next = Math.Min(_next * 2, _buffer.Length);
            }
            _content.Position = _position;
            int read = _content.Read(buffer, offset, count);
            _position += read;
            return read;
        }
        public override void Flush() { }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        protected override void Dispose(bool disposing) {
            if (disposing) _content.Dispose();
            base.Dispose(disposing);
        }
    }

    /// <summary>The end of an archive at its original offsets. Everything before it has gone by.</summary>
    private sealed class TailView : Stream {
        private readonly Stream _tail;
        private readonly long _start;
        internal TailView(Stream tail, long start) { _tail = tail; _start = start; }
        public override bool CanRead => true;
        public override bool CanSeek => true;
        public override bool CanWrite => false;
        public override long Length => _start + _tail.Length;
        public override long Position { get; set; }
        public override int Read(byte[] buffer, int offset, int count) {
            if (Position < _start)
                throw new NotSupportedException("The ZIP directory can only be checked with data from before it, which was already read. Read the archive without ReadZipForward.");
            _tail.Position = Position - _start;
            int read = _tail.Read(buffer, offset, count);
            Position += read;
            return read;
        }
        public override void Flush() { }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }
}
