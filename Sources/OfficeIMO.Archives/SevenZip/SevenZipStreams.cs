using OfficeIMO.Archives.Compression;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;

namespace OfficeIMO.Archives.SevenZip;

internal sealed class SevenZipFolder {
    internal const int Copy = 0;
    private const int Delta = 3;
    internal const int Lzma = 0x030101;
    internal const int Lzma2 = 0x21;
    internal const int BZip2 = 0x040202;
    internal const int Deflate = 0x040108;
    internal const int Deflate64 = 0x040109;
    private const int Bcj2 = 0x0303011b;
    internal const long MaximumFolderBytes = 256L * 1024 * 1024;
    private const string DeclaredFolderLength = "SevenZipBZip2DeclaredLength";
    private readonly SevenZipBcj2Folder? _bcj2;

    internal SevenZipFolder(int method, byte[] properties, int? deltaDistance, SevenZipBranchFilter? branchFilter,
        long offset, long packedSize, uint? packedCrc, SevenZipAes? aes, long? aesLength) {
        Method = method;
        Properties = properties;
        DeltaDistance = deltaDistance;
        BranchFilter = branchFilter;
        Offset = offset;
        PackedSize = packedSize;
        PackedCrc = packedCrc;
        _aes = aes;
        _aesLength = aesLength;
    }

    internal SevenZipFolder(SevenZipBcj2Folder bcj2)
        : this(Bcj2, Array.Empty<byte>(), null, null, bcj2.Offset, bcj2.PackedSize, null, null, null) {
        _bcj2 = bcj2;
        Size = bcj2.Size;
    }

    private readonly SevenZipAes? _aes;
    private readonly long? _aesLength;
    internal bool IsEncrypted => _aes != null;
    internal bool IsSupportedEncryptedHeader => _aesLength == null || Method == Lzma;
    private long LogicalPackedSize => IsEncrypted ? _aesLength ?? Size : PackedSize;
    internal int Method { get; }
    private byte[] Properties { get; }
    internal int? DeltaDistance { get; }
    internal SevenZipBranchFilter? BranchFilter { get; }
    internal long Offset { get; }
    internal long PackedSize { get; }
    private uint? PackedCrc { get; }
    internal long Size { get; set; }
    internal uint? Crc { get; set; }
    internal bool HasFolderChecksum => Method == BZip2 || Crc.HasValue || PackedCrc.HasValue ||
        _bcj2?.HasPackedChecksums == true;
    internal long TemporaryBytes => _bcj2?.TemporaryBytes ?? 0;
    internal SevenZipExtent[] Extents { get; set; } = Array.Empty<SevenZipExtent>();

    internal ArchiveCompression Compression => Method switch {
        Copy => ArchiveCompression.Stored,
        Lzma => ArchiveCompression.Lzma,
        Lzma2 => ArchiveCompression.Lzma2,
        BZip2 => ArchiveCompression.BZip2,
        Deflate => ArchiveCompression.Deflate,
        Deflate64 => ArchiveCompression.Deflate64,
        Bcj2 => ArchiveCompression.Bcj2,
        _ => ArchiveCompression.Unknown
    };

    internal void ValidateLayout() {
        long packedSize = LogicalPackedSize;
        if (_aes != null) SevenZipAes.ValidateExtent(PackedSize, packedSize);
        ValidateCoderLayout(Method, Properties, packedSize, Size);
    }

    internal static void ValidateCoderLayout(int method, byte[] properties, long packedSize, long size) {
        switch (method) {
            case Copy when packedSize != size || properties.Length != 0:
                throw SevenZipInput.Invalid("The 7z Copy coder has inconsistent sizes or properties.");
            case Lzma when packedSize < 5 || properties.Length != 5 || properties[0] >= 225:
                throw SevenZipInput.Invalid("The 7z LZMA coder has an invalid packed size or properties.");
            case Lzma2 when packedSize == 0 || properties.Length != 1 || properties[0] > 40:
                throw SevenZipInput.Invalid("The 7z LZMA2 coder has an invalid packed size or dictionary property.");
            case BZip2 when packedSize < 14 || properties.Length != 0:
                throw SevenZipInput.Invalid("The 7z BZip2 coder needs one complete member and empty properties.");
            case Deflate or Deflate64 when properties.Length != 0:
                throw new NotSupportedException("The 7z Deflate coder needs empty properties.");
            case Deflate or Deflate64 when packedSize < 2:
                throw SevenZipInput.Invalid("The 7z Deflate coder needs a complete packed stream.");
        }
    }

    internal void ValidateAesChecksumCoverage(bool encodedHeader) {
        if (!IsEncrypted || Crc.HasValue) return;
        bool covered = encodedHeader
            ? Extents.Length == 1 && Extents[0].Length == Size && Extents[0].Crc.HasValue
            : Extents.All(extent => extent.Length == 0 || extent.Crc.HasValue);
        if (!covered)
            throw new NotSupportedException("The encrypted 7z folder lacks decoded CRC coverage.");
    }

    internal long MinimumReadWork(ArchiveBlockBudget budget, ISet<(int Power, string Salt)>? plannedKeys) {
        long work = MinimumWork;
        if (_aes != null) work += Math.Min(_aes.UncachedKeyWork(budget, plannedKeys), long.MaxValue - work);
        return work;
    }

    private long MinimumWork {
        get {
            long work = Math.Max(8192, Math.Max(PackedSize, Size));
            if (_bcj2 is { } bcj2)
                return SevenZipBcj2Folder.SaturatingAdd(SevenZipBcj2Folder.SaturatingAdd(work, bcj2.FilterWork), bcj2.PackedChecksumWork);
            if (PackedCrc.HasValue) work += Math.Min(PackedSize, long.MaxValue - work);
            if (IsEncrypted) work += Math.Min(PackedSize, long.MaxValue - work);
            if (DeltaDistance.HasValue || BranchFilter.HasValue) work += Math.Min(Size, long.MaxValue - work);
            return work;
        }
    }

    internal byte[] Decode(Stream source, long maximum, string limitName, ArchiveBlockBudget budget, CancellationToken token,
        string subject = "7z folder") {
        token.ThrowIfCancellationRequested();
        ArchiveLimits.Check(Size, Math.Min(maximum, MaximumFolderBytes), limitName);
        if (Compression == ArchiveCompression.Unknown)
            throw new NotSupportedException($"7z compression method 0x{Method:x} is unsupported.");
        if (_bcj2 is { } bcj2) {
            ChargeDecode(budget, token);
            var bcj2Output = new byte[(int)Size];
            using var destination = new MemoryStream(bcj2Output, writable: true);
            using var sink = new SevenZipFolderSink(this, _ => destination, leaveOutputOpen: true, token);
            bcj2.Decode(source, sink, budget, token);
            sink.Complete();
            return bcj2Output;
        }

        using Stream packed = OpenPacked(source, budget, token, subject);
        var output = new byte[(int)Size];
        if (IsEncrypted) {
            try {
                using var destination = new MemoryStream(output, writable: true);
                DecodePrepared(packed, budget, _ => destination, leaveOutputOpen: true, token, subject);
                return output;
            } catch {
                Array.Clear(output, 0, output.Length);
                throw;
            }
        }

        switch (Method) {
            case Copy:
                SevenZipInput.Fill(packed, output, 0, output.Length, token);
                break;
            case Lzma:
                LzmaFolderDecoder.DecodeLzma(packed, Properties, output, budget, token);
                break;
            case Lzma2:
                LzmaFolderDecoder.DecodeLzma2(packed, Properties, output, budget, token);
                break;
            case BZip2:
                using (var destination = new MemoryStream(output, writable: true))
                    DecodeBZip2(packed, destination.Write, budget, token);
                break;
            case Deflate:
            case Deflate64:
                using (var destination = new MemoryStream(output, writable: true))
                    DecodeDeflate(packed, destination.Write, token);
                break;
        }
        if (DeltaDistance is int distance) {
            var filter = new DeltaFilter(distance);
            for (int offset = 0; offset < output.Length;) {
                token.ThrowIfCancellationRequested();
                int count = Math.Min(65536, output.Length - offset);
                filter.Decode(output, offset, output, offset, count);
                offset += count;
            }
        }
        if (BranchFilter is { } branch) {
            if (packed.Position != packed.Length)
                throw SevenZipInput.Invalid("The 7z packed stream does not end at its declared boundary.");
            int written = 0;
            var filter = new BranchFilter(branch.Kind, branch.StartOffset, (bytes, offset, count) => {
                Buffer.BlockCopy(bytes, offset, output, written, count);
                written += count;
            });
            for (int offset = 0; offset < output.Length;) {
                token.ThrowIfCancellationRequested();
                int count = Math.Min(65536, output.Length - offset);
                filter.Write(output, offset, count);
                offset += count;
            }
            filter.Finish();
        }
        SevenZipInput.VerifyChecksum(output, 0, output.Length, Crc, "folder", token);
        foreach (SevenZipExtent entry in Extents) {
            token.ThrowIfCancellationRequested();
            SevenZipInput.VerifyChecksum(output, (int)entry.Offset, (int)entry.Length, entry.Crc, "member", token);
        }
        return output;
    }

    /// <summary>Decodes a folder into private destinations. Every substream is checked, including those without an output.</summary>
    internal void DecodeTo(Stream source, long maximum, ArchiveBlockBudget budget, Func<int, Stream?> openOutput,
        bool leaveOutputOpen, CancellationToken token, string subject = "7z folder") {
        token.ThrowIfCancellationRequested();
        ArchiveLimits.Check(Size, Math.Min(maximum, MaximumFolderBytes), nameof(ArchiveReaderOptions.MaxExpandedBytes));
        if (Compression == ArchiveCompression.Unknown)
            throw new NotSupportedException($"7z compression method 0x{Method:x} is unsupported.");
        if (_bcj2 is { } bcj2) {
            ChargeDecode(budget, token);
            using var sink = new SevenZipFolderSink(this, openOutput, leaveOutputOpen, token);
            bcj2.Decode(source, sink, budget, token);
            sink.Complete();
            return;
        }

        using Stream packed = OpenPacked(source, budget, token, subject);
        DecodePrepared(packed, budget, openOutput, leaveOutputOpen, token, subject);
    }

    private Stream OpenPacked(Stream source, ArchiveBlockBudget budget, CancellationToken token, string subject) {
        ChargeDecode(budget, token);
        var packed = new BufferedStream(new SeekableReadWindowStream(source, Offset, PackedSize, preserveSourcePosition: false), 8192);
        try {
            if (PackedCrc is { } checksum) VerifyPackedChecksum(packed, checksum, token);
            return _aes == null ? packed : _aes.Open(packed, LogicalPackedSize, budget.SevenZipPassword, subject, budget, token);
        } catch { packed.Dispose(); throw; }
    }

    private void DecodePrepared(Stream packed, ArchiveBlockBudget budget, Func<int, Stream?> openOutput,
        bool leaveOutputOpen, CancellationToken token, string subject) {
        using var sink = new SevenZipFolderSink(this, openOutput, leaveOutputOpen, token);
        try {
            DecodeContents(packed, budget, sink, token);
        } catch (Exception failure) when (IsEncrypted && !sink.DestinationFailed &&
            failure is InvalidDataException or ArchiveCorruptionException or BZip2RandomizedBlockException) {
            throw SevenZipAes.Unverified(subject);
        }
    }

    private void DecodeContents(Stream packed, ArchiveBlockBudget budget, SevenZipFolderSink sink, CancellationToken token) {
        if (Method == Copy) {
            var buffer = new byte[(int)Math.Min(Size, 65536)];
            while (sink.Written < Size) {
                int count = (int)Math.Min(buffer.Length, Size - sink.Written);
                SevenZipInput.Fill(packed, buffer, 0, count, token);
                sink.Write(buffer, 0, count);
            }
        } else if (Method == BZip2) {
            DecodeBZip2(packed, sink.Write, budget, token);
        } else if (Method is Deflate or Deflate64) {
            DecodeDeflate(packed, sink.Write, token);
        } else {
            uint declaredDictionary = Method == Lzma
                ? SevenZipInput.UInt32At(Properties, 1)
                : LzmaFolderDecoder.Lzma2DictionarySize(Properties[0]);
            // No match can reach before the start of the folder. Large declared windows need only this much history.
            uint dictionary = (uint)Math.Min(declaredDictionary, Size);
            var decoder = LzmaFolderDecoder.CreateStreaming(dictionary, sink, budget, chargeChunkExpansion: false);
            if (Method == Lzma) decoder.DecodeLzmaStreaming(packed, Properties[0], budget, token);
            else decoder.DecodeLzma2Streaming(packed, budget, token);
        }
        if (packed.Position != packed.Length)
            throw SevenZipInput.Invalid("The 7z packed stream does not end at its declared boundary.");
        sink.Complete();
    }

    private void ChargeDecode(ArchiveBlockBudget budget, CancellationToken token) {
        _bcj2?.CheckResources(budget, token);
        if (Method is Deflate or Deflate64) {
            int historySize = OfficeDeflateStreamValidator.InflateHistorySize(Size, Method == Deflate64);
            ArchiveLimits.Check(historySize, budget.MaximumWindow, nameof(ArchiveDecompressionOptions.MaxWindowBytes));
        }
        budget.Charge(Size, MinimumWork);
    }

    private void DecodeDeflate(Stream packed, Action<byte[], int, int> emit, CancellationToken token) {
        // The inflater owns this window. The folder retains the packed stream for its boundary check.
        var window = new SeekableReadWindowStream(packed, 0, PackedSize);
        bool extended = Method == Deflate64;
        using Stream inflater = extended
            ? OfficeDeflateStreamValidator.OpenInflate64Stream(window, Size, token)
            : OfficeDeflateStreamValidator.OpenInflateStream(window, Size, token);
        var buffer = new byte[8192];
        while (true) {
            int read;
            try {
                read = inflater.Read(buffer, 0, buffer.Length);
            } catch (Exception failure) when (failure is InvalidDataException or ArchiveCorruptionException) {
                throw new ArchiveCorruptionException(extended ? "7z Deflate64" : "7z Deflate", Offset,
                    "one raw stream with exact packed and decoded lengths", failure);
            }
            if (read == 0) break;
            emit(buffer, 0, read);
        }
    }

    private void DecodeBZip2(Stream packed, Action<byte[], int, int> emit, ArchiveBlockBudget budget, CancellationToken token) {
        try {
            long length = BZip2Decoder.Decode(packed, emit, Size, DeclaredFolderLength, budget, token,
                allowConcatenated: false, chargeExpansion: false);
            if (length != Size) throw SevenZipInput.Invalid("The 7z BZip2 output is shorter than its declared folder size.");
        } catch (OfficeInspectionResourceLimitException failure) when (failure.LimitName == DeclaredFolderLength) {
            throw new ArchiveCorruptionException("The 7z BZip2 output exceeds its declared folder size.", failure);
        }
    }

    internal readonly record struct CoderLayout(int Method, byte[] Properties, int? DeltaDistance = null,
        SevenZipBranchFilter? BranchFilter = null, SevenZipAes? Aes = null, int? AesOutput = null,
        SevenZipBcj2Layout? Bcj2 = null, bool DirectBranch = false);

    internal static CoderLayout ReadCoder(SevenZipInput input, bool allowBcj2) {
        int count = input.Count(16, "MaxSevenZipCodersPerFolder");
        if (count == 0) throw SevenZipInput.Invalid("A 7z folder declares no coders.");
        var coders = new SevenZipCoder[count];
        int bcj = -1;
        bool simple = true;
        for (int i = 0; i < count; i++) {
            int flags = input.Byte();
            int length = flags & 15;
            if (length == 0 || (flags & 0xc0) != 0)
                throw new NotSupportedException("The 7z coder uses unsupported reserved or alternative flags.");
            ulong id = 0;
            for (int j = 0; j < length; j++) id = (id << 8) | input.Byte();
            int method = length > 4 || id > int.MaxValue ? -1 : (int)id;
            // Coder IDs are byte strings, so a leading zero is not an alias for a branch method.
            if (method == Bcj2 && length != 4) method = -1;
            if (SevenZipBranchFilter.TryIdentify(method, out _) && length != (method < 256 ? 1 : 4)) method = -1;
            if ((method is Deflate or Deflate64) && length != 3) method = -1;
            if (method == SevenZipAes.MethodId && length != 4) method = -1;
            bool explicitArity = (flags & 0x10) != 0;
            long inputs = explicitArity ? input.Size() : 1;
            long outputs = explicitArity ? input.Size() : 1;
            simple &= inputs == 1 && outputs == 1;
            byte[] properties = (flags & 0x20) == 0 ? Array.Empty<byte>() : input.Bytes(input.Count(64, "MaxSevenZipCoderProperties"));
            coders[i] = new SevenZipCoder(method, properties, inputs, outputs);
            if (method == Bcj2) {
                if (!allowBcj2) throw new NotSupportedException("BCJ2-coded 7z headers are unsupported.");
                if (bcj >= 0) throw new NotSupportedException("A 7z folder with multiple BCJ2 coders is unsupported.");
                bcj = i;
            }
        }
        if (bcj >= 0)
            return new CoderLayout(Bcj2, Array.Empty<byte>(), Bcj2: SevenZipBcj2Layout.Read(input, coders, bcj));
        if (simple && count == 3 && coders[0].Method == SevenZipAes.MethodId &&
            coders[1].Method is Copy or Lzma or Lzma2) {
            var terminal = SevenZipBranchFilter.Read(coders[2].Method, coders[2].Properties);
            long firstInput = input.Size(), firstOutput = input.Size();
            long lastInput = input.Size(), lastOutput = input.Size();
            if ((firstInput, firstOutput, lastInput, lastOutput) is not ((1, 0, 2, 1) or (2, 1, 1, 0)))
                throw SevenZipInput.Invalid("The encrypted 7z branch chain has invalid bind pairs.");
            return new CoderLayout(coders[1].Method, coders[1].Properties, BranchFilter: terminal,
                Aes: new SevenZipAes(coders[0].Properties), AesOutput: 0);
        }
        if (!simple || count > 2)
            throw new NotSupportedException("The 7z coder chain or multiple packed streams are unsupported.");
        if (count == 1) {
            var coder = coders[0];
            if (SevenZipBranchFilter.TryIdentify(coder.Method, out _))
                return new CoderLayout(Copy, Array.Empty<byte>(),
                    BranchFilter: SevenZipBranchFilter.Read(coder.Method, coder.Properties), DirectBranch: true);
            return coder.Method == SevenZipAes.MethodId
                ? new CoderLayout(Copy, Array.Empty<byte>(), Aes: new SevenZipAes(coder.Properties))
                : new CoderLayout(coder.Method, coder.Properties);
        }

        // Two single-input, single-output coders have one bind pair. The bound input belongs to the final filter.
        long boundInput = input.Size();
        long boundOutput = input.Size();
        if (boundInput >= count || boundOutput >= count || boundInput == boundOutput)
            throw SevenZipInput.Invalid("The 7z coder chain has an invalid bind pair.");
        var filter = coders[(int)boundInput];
        var compression = coders[(int)boundOutput];
        if (compression.Method == SevenZipAes.MethodId) {
            if (SevenZipBranchFilter.TryIdentify(filter.Method, out _))
                return new CoderLayout(Copy, Array.Empty<byte>(), BranchFilter: SevenZipBranchFilter.Read(filter.Method, filter.Properties),
                    Aes: new SevenZipAes(compression.Properties), AesOutput: (int)boundOutput, DirectBranch: true);
            if (filter.Method is not (Copy or Lzma or Lzma2 or BZip2))
                throw new NotSupportedException("The downstream 7z coder for AES is unsupported.");
            return new CoderLayout(filter.Method, filter.Properties, Aes: new SevenZipAes(compression.Properties),
                AesOutput: (int)boundOutput);
        }
        if (compression.Method is not (Copy or Lzma or Lzma2))
            throw new NotSupportedException("The upstream 7z coder for a filter is unsupported.");
        if (filter.Method == Delta) {
            if (filter.Properties.Length != 1)
                throw SevenZipInput.Invalid("The 7z Delta filter needs exactly one distance byte.");
            return new CoderLayout(compression.Method, compression.Properties, filter.Properties[0] + 1);
        }
        var branch = SevenZipBranchFilter.Read(filter.Method, filter.Properties);
        return new CoderLayout(compression.Method, compression.Properties, BranchFilter: branch);
    }

    internal static void VerifyPackedChecksum(Stream source, uint expected, CancellationToken token) {
        var buffer = new byte[65536];
        uint crc = OfficeCrc32.Begin();
        int read;
        while ((read = source.Read(buffer, 0, buffer.Length)) != 0) {
            token.ThrowIfCancellationRequested();
            crc = OfficeCrc32.Append(crc, buffer, 0, read);
        }
        if (OfficeCrc32.Complete(crc) != expected) throw SevenZipInput.Invalid("The 7z packed stream checksum does not match.");
        source.Position = 0;
    }
}

internal readonly struct SevenZipExtent {
    internal SevenZipExtent(long offset, long length, uint? crc) {
        Offset = offset;
        Length = length;
        Crc = crc;
    }

    internal long Offset { get; }
    internal long Length { get; }
    internal uint? Crc { get; }
}
