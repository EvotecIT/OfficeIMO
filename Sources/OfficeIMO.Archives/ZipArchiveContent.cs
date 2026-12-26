using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;

namespace OfficeIMO.Archives;

internal static partial class ZipArchiveContent {
    private const string MemberLengthMismatch = "ZIP member length does not match its declaration.";

    internal static void Read(Stream source, ArchiveLimits limits,
        Action<string, Stream, OfficeArchiveSafety.ZipCentralDirectoryRecord> consume, CancellationToken token,
        Action<string, OfficeArchiveSafety.ZipCentralDirectoryRecord>? directory = null, IReadOnlyList<long>? volumeStarts = null) {
        long work = 0;
        foreach (var (record, path) in SelectFiles(source, limits, ref work, token, directory, volumeStarts)) {
            token.ThrowIfCancellationRequested();
            Charge(record, limits, ref work);
            using var payload = OpenMember(source, record, limits, path, ref work, token);
            if (directory != null && payload.Cipher == ZipCipher.ZipCrypto) {
                using Stream staged = OfficeTemporaryFile.Create("officeimo-zipcrypto-", ".tmp", FileOptions.SequentialScan, out _);
                payload.CopyTo(staged);
                payload.Finish();
                staged.Position = 0;
                consume(path, staged, record);
            } else {
                consume(path, payload, record);
                payload.Finish();
            }
        }
    }

    internal static void ReadInMemory(Stream source, ArchiveLimits limits, Action<string, byte[]> consume, CancellationToken token,
        IReadOnlyList<long>? volumeStarts = null) {
        long work = 0;
        foreach (var (record, path) in SelectFiles(source, limits, ref work, token, volumeStarts: volumeStarts)) {
            token.ThrowIfCancellationRequested();
            ArchiveLimits.Check(record.UncompressedSize, Math.Min(limits.Entry, int.MaxValue), nameof(ArchiveDecompressionOptions.MaxEntryBytes));
            Charge(record, limits, ref work);
            consume(path, ReadVerified(source, record, limits, path, ref work, token, fromStrictReader: true));
        }
    }

    internal static bool IsDirectory(string name) => name.EndsWith("/", StringComparison.Ordinal) || name.EndsWith("\\", StringComparison.Ordinal);

    private static List<(OfficeArchiveSafety.ZipCentralDirectoryRecord Record, string Path)> SelectFiles(Stream source,
        ArchiveLimits limits, ref long work, CancellationToken token,
        Action<string, OfficeArchiveSafety.ZipCentralDirectoryRecord>? directory = null, IReadOnlyList<long>? volumeStarts = null) {
        // Scan metadata before opening payloads. Raw compressed windows avoid runtime-specific decoded-size clamps;
        // WriteStream proves decoded EOF and the declared length, and CRC binds the emitted bytes to the record.
        var records = ReadDirectory(source, limits, token, volumeStarts);
        foreach (OfficeArchiveSafety.ZipCentralDirectoryRecord record in records) {
            ZipMemberScheme scheme = ZipEncryption.Describe(record, allowReadOnlyMethods: true);
            token.ThrowIfCancellationRequested();
            ZipEncryption.Validate(source, record, scheme);
        }
        var paths = new ArchivePaths(limits);
        var selected = new List<(OfficeArchiveSafety.ZipCentralDirectoryRecord Record, string Path)>();
        long declared = 0;
        foreach (OfficeArchiveSafety.ZipCentralDirectoryRecord record in records) {
            token.ThrowIfCancellationRequested();
            long length = record.UncompressedSize;
            string name = ArchiveZipNames.Decode(record, limits.ZipLegacyCodePage);
            if (IsDirectory(name)) {
                if (length != 0) throw ArchiveCorruption.Create("A ZIP directory member has content: " + name);
                Charge(record, limits, ref work);
                using (var payload = OpenMember(source, record, limits, name, ref work, token)) {
                    if (payload.Read(new byte[1], 0, 1) != 0) throw ArchiveCorruption.Create("A ZIP directory member has invalid empty content: " + name);
                    payload.Finish();
                }
                if (paths.Select(name.Substring(0, name.Length - 1), ArchiveEntryKind.Directory) is { } directoryPath)
                    directory?.Invoke(directoryPath, record);
                continue;
            }
            limits.CheckEntry(length);
            if (paths.Select(name, IsSymbolicLink(record) ? ArchiveEntryKind.SymbolicLink : ArchiveEntryKind.File) is not { } path) continue;
            // Declared lengths are binding: WriteStream never writes more than them and rejects short members.
            ArchiveLimits.Add(ref declared, length, limits.Expanded, nameof(ArchiveExtractionOptions.MaxExpandedBytes));
            selected.Add((record, path));
        }
        return selected;
    }

    internal static List<OfficeArchiveSafety.ZipCentralDirectoryRecord> ReadDirectory(Stream source, ArchiveLimits limits, CancellationToken token,
        IReadOnlyList<long>? volumeStarts = null) {
        return ReadDirectory(source, limits, token, out _, volumeStarts: volumeStarts);
    }

    internal static List<OfficeArchiveSafety.ZipCentralDirectoryRecord> ReadDirectory(Stream source, ArchiveLimits limits, CancellationToken token,
        out OfficeArchiveSafety.ZipCentralDirectoryScanResult scan, long maximumMetadataBytes = long.MaxValue,
        IReadOnlyList<long>? volumeStarts = null) {
        var records = new List<OfficeArchiveSafety.ZipCentralDirectoryRecord>();
        source.Position = 0;
        if (volumeStarts == null && limits.Prefix > 0) volumeStarts = ZipVolumeSnapshots.SingleVolume;
        scan = volumeStarts == null
            ? OfficeArchiveSafety.ScanZipCentralDirectoryForExtraction(source, source.Length, limits.Entries, records, token, maximumMetadataBytes)
            : OfficeArchiveSafety.ScanZipVolumeDirectory(source, volumeStarts, limits.Prefix, limits.Entries, records, token,
                Math.Min(maximumMetadataBytes, limits.Metadata));
        RequireDirectory(scan, limits);
        limits.Operation.AdmitEntries(records.Count);
        BoundStrictLocalExtents(records, token);
        return records;
    }

    /// <summary>Throws for a directory that the scan did not accept.</summary>
    internal static void RequireDirectory(OfficeArchiveSafety.ZipCentralDirectoryScanResult scan, ArchiveLimits limits) {
        if (scan.LimitExceeded) throw ArchiveLimits.Exceeded(nameof(ArchiveExtractionOptions.MaxEntryCount), limits.Entries);
        if (!scan.IsValid) {
            string message = scan.Error ?? "The ZIP central directory is malformed.";
            throw scan.ErrorOffset is long offset ? ArchiveCorruption.At(offset, message) : ArchiveCorruption.Create(message);
        }
    }

    private static void BoundStrictLocalExtents(List<OfficeArchiveSafety.ZipCentralDirectoryRecord> records, CancellationToken token) {
        if (!records.Any(HasStrictLocalExtent)) return;
        // Central order can differ from physical order and aliases can refer to the same local header.
        long[] starts = records.Select(record => record.LocalHeaderOffset).Distinct().OrderBy(offset => offset).ToArray();
        for (int index = 0; index < records.Count; index++) {
            token.ThrowIfCancellationRequested();
            var record = records[index];
            if (!HasStrictLocalExtent(record)) continue;
            int next = Array.BinarySearch(starts, record.LocalHeaderOffset) + 1;
            if (next < starts.Length)
                records[index] = record with { PayloadUpperBound = Math.Min(record.PayloadUpperBound, starts[next]) };
        }
    }

    private static bool HasStrictLocalExtent(OfficeArchiveSafety.ZipCentralDirectoryRecord record) =>
        record.CompressionMethod == ZipEncryption.Lzma && (record.Flags & 1) == 0
        || (record.CompressionMethod is ZipEncryption.Deflate64 or ZipEncryption.Xz) && (record.Flags & 9) == 8;

    internal static ArchiveDiagnostic? Unsupported(OfficeArchiveSafety.ZipCentralDirectoryRecord record, string? password, out ZipMemberScheme scheme) {
        ArchiveDiagnostic? problem = ZipEncryption.Inspect(record, out scheme, allowReadOnlyMethods: true);
        if (problem == null && scheme.Encrypted && password == null)
            return new ArchiveDiagnostic(PasswordRequired, "The ZIP member is encrypted; supply Password to read it.");
        return problem;
    }

    /// <summary>Diagnostic code for encrypted members inspected without a password.</summary>
    internal const string PasswordRequired = "ZIP_PASSWORD";

    /// <summary>Opens a member's decoded content with length and checksum verification.</summary>
    private static ZipMemberStream OpenMember(Stream source, OfficeArchiveSafety.ZipCentralDirectoryRecord record, ArchiveLimits limits,
        string name, ref long work, CancellationToken token) {
        ZipMemberScheme scheme = ZipEncryption.Describe(record, allowReadOnlyMethods: true);
        if (scheme.Method == ZipEncryption.Deflate64) {
            int historySize = OfficeDeflateStreamValidator.InflateHistorySize(record.UncompressedSize, deflate64: true);
            ArchiveLimits.Check(historySize, limits.Window, nameof(ArchiveDecompressionOptions.MaxWindowBytes));
        }
        Stream decoded = IsFramedMethod(scheme.Method)
            ? OpenFramedMember(source, record, scheme, limits, name, ref work, token)
            : ZipEncryption.Open(source, record, scheme, limits.ZipPassword, name, token);
        return new ZipMemberStream(decoded, record, scheme, name, token);
    }

    internal static int? UnixMode(OfficeArchiveSafety.ZipCentralDirectoryRecord record) =>
        (record.MadeBy >> 8) is 3 or 19 ? (int)((record.ExternalAttributes >> 16) & 0xFFF) : null;

    /// <summary>Whether a Unix-made member's mode marks it as a symbolic link whose content is the target.</summary>
    internal static bool IsSymbolicLink(OfficeIMO.Core.Internal.OfficeArchiveSafety.ZipCentralDirectoryRecord record) =>
        (record.MadeBy >> 8) is 3 or 19 && (record.ExternalAttributes >> 16 & 0xF000) == 0xA000;

    internal static void Charge(OfficeArchiveSafety.ZipCentralDirectoryRecord record, ArchiveLimits limits, ref long work) {
        long next = work;
        long charge = Work(record);
        ArchiveLimits.Add(ref next, charge, limits.DecompressionWork.MaxBytes, nameof(ArchiveDecompressionOptions.MaxDecompressionWorkBytes));
        limits.Operation.ReserveRead(record.UncompressedSize, record.UncompressedSize, charge);
        work = next;
    }

    /// <summary>Refuses what <see cref="Charge"/> would refuse, without charging it. The ratio can be left for later.</summary>
    internal static void CheckCharge(OfficeArchiveSafety.ZipCentralDirectoryRecord record, ArchiveLimits limits, long work, bool checksRatio) {
        long charge = Work(record);
        ArchiveLimits.Add(ref work, charge, limits.DecompressionWork.MaxBytes, nameof(ArchiveDecompressionOptions.MaxDecompressionWorkBytes));
        limits.Operation.CheckRead(record.UncompressedSize, record.UncompressedSize, charge, checksRatio);
    }

    internal static long Work(OfficeArchiveSafety.ZipCentralDirectoryRecord record) {
        long aesWork = ZipEncryption.AesWork(record);
        if (aesWork > long.MaxValue - record.CompressedSize) return long.MaxValue;
        long fixedWork = record.CompressedSize + aesWork;
        return record.UncompressedSize > (long.MaxValue - fixedWork) / 2
            ? long.MaxValue : fixedWork + 2 * record.UncompressedSize;
    }

    internal static void CopyVerified(Stream source, OfficeArchiveSafety.ZipCentralDirectoryRecord record, ArchiveLimits limits, string name,
        Stream destination, ref long work, CancellationToken token) {
        ZipMemberScheme scheme = ZipEncryption.Describe(record, allowReadOnlyMethods: true);
        if (IsFramedMethod(scheme.Method)) {
            using var checkedOutput = new ZipChecksumOutput(destination);
            try {
                DecodeFramedMember(source, record, scheme, limits, name, checkedOutput, ref work, token);
                if (scheme.ChecksCrc && checkedOutput.Crc32 != record.Crc32)
                    throw ArchiveCorruption.Create("ZIP member checksum does not match: " + name);
            } catch (Exception error) when (scheme.Cipher == ZipCipher.ZipCrypto && error is InvalidDataException or OfficeInvalidFileException) {
                throw PasswordOrDamage(error, name);
            }
            return;
        }
        if (record.UncompressedSize <= DirectCopyBytes && ReadDirect(source, record, token) is { } direct) {
            destination.Write(direct, 0, direct.Length);
            return;
        }
        using var payload = OpenMember(source, record, limits, name, ref work, token);
        var buffer = new byte[(int)Math.Min(65536, record.UncompressedSize + 1)];
        while (true) {
            token.ThrowIfCancellationRequested();
            int read = payload.Read(buffer, 0, buffer.Length);
            if (read == 0) break;
            destination.Write(buffer, 0, read);
        }
        payload.Finish();
    }

    // Larger members are copied in blocks rather than held whole.
    private const int DirectCopyBytes = 256 * 1024;

    internal static byte[] ReadVerified(Stream source, OfficeArchiveSafety.ZipCentralDirectoryRecord record, ArchiveLimits limits, string name,
        ref long work, CancellationToken token, bool fromStrictReader = false) {
        if (record.UncompressedSize > int.MaxValue) throw ArchiveLimits.Exceeded("MaxEntryBytes", int.MaxValue);
        if (ReadDirect(source, record, token) is { } direct) return direct;
        bool smallMember = record.UncompressedSize <= ArchiveDecompressionOptions.DefaultMaxEntryBytes;
        ZipMemberScheme scheme = ZipEncryption.Describe(record, allowReadOnlyMethods: true);
        if (IsFramedMethod(scheme.Method)) {
            if (smallMember) {
                var bytes = new byte[(int)record.UncompressedSize];
                using var output = new MemoryStream(bytes, writable: true);
                CopyVerified(source, record, limits, name, output, ref work, token);
                return bytes;
            }
            using var grown = new OfficeChunkedWriteStream();
            CopyVerified(source, record, limits, name, grown, ref work, token);
            return grown.ToArray();
        }
        using var payload = OpenMember(source, record, limits, name, ref work, token);
        byte[] result;
        if (fromStrictReader) {
            result = smallMember ? ReadDeclaredPayload(payload, (int)record.UncompressedSize, token)
                : OfficeStreamReader.ReadForwardBytes(payload, token, record.UncompressedSize);
        } else {
            result = payload.Guard(() => ReadDeclaredPayload(payload, (int)record.UncompressedSize, token,
                "ZIP member is shorter than its declared length."));
        }
        payload.Finish();
        return result;
    }

    internal static byte[] ReadDeclaredPayload(Stream payload, int length, CancellationToken token,
        string shortReadMessage = MemberLengthMismatch) {
        byte[] result = ArchiveBuffers.Allocate(length);
        for (int offset = 0; offset < result.Length;) {
            token.ThrowIfCancellationRequested();
            int read = payload.Read(result, offset, Math.Min(65536, result.Length - offset));
            if (read == 0) throw ArchiveCorruption.Create(shortReadMessage);
            offset += read;
        }
        return result;
    }

    private static OfficePasswordException PasswordOrDamage(Exception error, string name) =>
        new(OfficeLimitOwners.Archives, OfficePasswordFailureReason.Incorrect,
            $"The password does not open ZIP member '{name}', or the member is damaged.", error, name);

    /// <summary>Forwards a member's decoded bytes while enforcing its declared length and accumulating the ZIP (IEEE)
    /// CRC-32 shared with PNG. For traditional ZipCrypto, whose password check is a single byte, a decode failure
    /// after the check passed is reported as a wrong password or damaged member.</summary>
    internal sealed class ZipMemberStream : Stream {
        private readonly Stream _inner;
        private readonly OfficeArchiveSafety.ZipCentralDirectoryRecord _record;
        private readonly ZipMemberScheme _scheme;
        private readonly string _name;
        private readonly CancellationToken _token;
        private uint _crc = OfficeCrc32.Begin();
        private long _read;
        internal ZipMemberStream(Stream inner, OfficeArchiveSafety.ZipCentralDirectoryRecord record, ZipMemberScheme scheme, string name,
            CancellationToken token) {
            _inner = inner; _record = record; _scheme = scheme; _name = name; _token = token;
        }

        internal ZipCipher Cipher => _scheme.Cipher;

        /// <summary>Proves decoded EOF at the declared length and checks the CRC where the scheme stores one.</summary>
        internal void Finish() => Guard(() => {
            if (ReadByte() != -1 || _read != _record.UncompressedSize) throw ArchiveCorruption.Create(MemberLengthMismatch);
            if (_scheme.ChecksCrc && OfficeCrc32.Complete(_crc) != _record.Crc32)
                throw ArchiveCorruption.Create("ZIP member checksum does not match: " + _name);
            return true;
        });

        internal T Guard<T>(Func<T> action) {
            if (_scheme.Cipher != ZipCipher.ZipCrypto) return action();
            try {
                return action();
            } catch (Exception error) when (error is InvalidDataException or OfficeInvalidFileException) {
                throw PasswordOrDamage(error, _name);
            }
        }

        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override int Read(byte[] buffer, int offset, int count) {
            _token.ThrowIfCancellationRequested();
            int read;
            try { read = _inner.Read(buffer, offset, count); }
            catch (Exception error) when ((error is InvalidDataException or OfficeInvalidFileException) && _scheme.Cipher == ZipCipher.ZipCrypto) { throw PasswordOrDamage(error, _name); }
            if (read > _record.UncompressedSize - _read) throw ArchiveCorruption.Create("ZIP member exceeds its declared length.");
            _read += read;
            if (read > 0) _crc = OfficeCrc32.Append(_crc, buffer, offset, read);
            return read;
        }
        public override void Flush() { }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        protected override void Dispose(bool disposing) {
            if (disposing) _inner.Dispose();
            base.Dispose(disposing);
        }
    }
}
