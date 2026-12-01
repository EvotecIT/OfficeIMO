using OfficeIMO.Archives.Compression;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;

namespace OfficeIMO.Archives.SevenZip;

internal sealed class SevenZipFolder {
    internal const int Copy = 0;
    private const int Delta = 3;
    private const int X86 = 0x03030103;
    private const int Arm = 0x03030501;
    private const int Arm64 = 0x0a;
    internal const int Lzma = 0x030101;
    internal const int Lzma2 = 0x21;
    internal const int BZip2 = 0x040202;
    internal const int Deflate = 0x040108;
    internal const int Deflate64 = 0x040109;
    private const int Bcj2 = 0x0303011b;
    private readonly SevenZipBcj2Folder? _bcj2;
    private const int Aes = 0x06f10701;
    private const long MaximumFolderBytes = 256L * 1024 * 1024;
    private const string DeclaredFolderLength = "SevenZipBZip2DeclaredLength";

    internal SevenZipFolder(int method, byte[] properties, int? deltaDistance, SevenZipBranchFilter? branchFilter,
        long offset, long packedSize, uint? packedCrc) {
        Method = method;
        Properties = properties;
        DeltaDistance = deltaDistance;
        BranchFilter = branchFilter;
        Offset = offset;
        PackedSize = packedSize;
        PackedCrc = packedCrc;
    }

    internal SevenZipFolder(SevenZipBcj2Folder bcj2)
        : this(Bcj2, Array.Empty<byte>(), null, null, bcj2.Offset, bcj2.PackedSize, null) {
        _bcj2 = bcj2;
        Size = bcj2.Size;
    }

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
        Copy => ArchiveCompression.Store,
        Lzma => ArchiveCompression.Lzma,
        Lzma2 => ArchiveCompression.Lzma2,
        BZip2 => ArchiveCompression.BZip2,
        Deflate => ArchiveCompression.Deflate,
        Deflate64 => ArchiveCompression.Deflate64,
        Bcj2 => ArchiveCompression.Bcj2,
        _ => ArchiveCompression.Unknown
    };

    internal void ValidateLayout() => ValidateCoderLayout(Method, Properties, PackedSize, Size);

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

    internal long MinimumWork {
        get {
            long work = Math.Max(8192, Math.Max(PackedSize, Size));
            if (_bcj2 is { } bcj2)
                return SevenZipBcj2Folder.SaturatingAdd(SevenZipBcj2Folder.SaturatingAdd(work, bcj2.FilterWork), bcj2.PackedChecksumWork);
            if (PackedCrc.HasValue) work += Math.Min(PackedSize, long.MaxValue - work);
            if (DeltaDistance.HasValue || BranchFilter.HasValue) work += Math.Min(Size, long.MaxValue - work);
            return work;
        }
    }

    internal byte[] Decode(Stream source, long maximum, string limitName, ArchiveBlockBudget budget, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        ArchiveLimits.Check(Size, Math.Min(maximum, MaximumFolderBytes), limitName);
        if (Compression == ArchiveCompression.Unknown)
            throw new NotSupportedException($"7z compression method 0x{Method:x} is unsupported.");
        ChargeDecode(budget, token);
        var output = new byte[(int)Size];
        if (_bcj2 is { } bcj2) {
            using var destination = new MemoryStream(output, writable: true);
            using var sink = new SevenZipFolderSink(this, _ => destination, leaveOutputOpen: true, token);
            bcj2.Decode(source, sink, budget, token);
            sink.Complete();
            return output;
        }

        using var slice = new SeekableReadWindowStream(source, Offset, PackedSize, preserveSourcePosition: false);
        using var packed = new BufferedStream(slice, 8192);
        if (PackedCrc is { } checksum) VerifyPackedChecksum(packed, checksum, token);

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
            var filter = new BranchFilterDecoder(branch.Kind, branch.StartOffset, (bytes, offset, count) => {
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
        bool leaveOutputOpen, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        ArchiveLimits.Check(Size, Math.Min(maximum, MaximumFolderBytes), nameof(ArchiveInspectionOptions.MaxExpandedBytes));
        if (Compression == ArchiveCompression.Unknown)
            throw new NotSupportedException($"7z compression method 0x{Method:x} is unsupported.");
        ChargeDecode(budget, token);

        using var sink = new SevenZipFolderSink(this, openOutput, leaveOutputOpen, token);
        if (_bcj2 is { } bcj2) {
            bcj2.Decode(source, sink, budget, token);
            sink.Complete();
            return;
        }

        using var slice = new SeekableReadWindowStream(source, Offset, PackedSize, preserveSourcePosition: false);
        using var packed = new BufferedStream(slice, 8192);
        if (PackedCrc is { } checksum) VerifyPackedChecksum(packed, checksum, token);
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
            ArchiveLimits.Check(historySize, budget.MaximumWindow, nameof(ArchiveReadOptions.MaxWindowBytes));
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
            } catch (InvalidDataException failure) {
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
            throw new InvalidDataException("The 7z BZip2 output exceeds its declared folder size.", failure);
        }
    }

    internal static (int Method, byte[] Properties, int? DeltaDistance, SevenZipBranchFilter? BranchFilter, SevenZipBcj2Layout? Bcj2)
        ReadCoder(SevenZipInput input, bool allowBcj2) {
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
            if ((method is X86 or Arm or Arm64 or Bcj2) && length != (method == Arm64 ? 1 : 4)) method = -1;
            if ((method is Deflate or Deflate64) && length != 3) method = -1;
            if (method == Aes) throw new NotSupportedException("Encrypted 7z archives are unsupported.");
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
            return (Bcj2, Array.Empty<byte>(), null, null, SevenZipBcj2Layout.Read(input, coders, bcj));
        if (!simple || count > 2)
            throw new NotSupportedException("The 7z coder chain or multiple packed streams are unsupported.");
        if (count == 1) return (coders[0].Method, coders[0].Properties, null, null, null);

        // Two single-input, single-output coders have one bind pair. The bound input belongs to the final filter.
        long boundInput = input.Size();
        long boundOutput = input.Size();
        if (boundInput >= count || boundOutput >= count || boundInput == boundOutput)
            throw SevenZipInput.Invalid("The 7z coder chain has an invalid bind pair.");
        var filter = coders[(int)boundInput];
        var compression = coders[(int)boundOutput];
        if (compression.Method is not (Copy or Lzma or Lzma2))
            throw new NotSupportedException("The upstream 7z coder for a filter is unsupported.");
        if (filter.Method == Delta) {
            if (filter.Properties.Length != 1)
                throw SevenZipInput.Invalid("The 7z Delta filter needs exactly one distance byte.");
            return (compression.Method, compression.Properties, filter.Properties[0] + 1, null, null);
        }
        var branch = ReadBranchFilter(filter.Method, filter.Properties);
        return (compression.Method, compression.Properties, null, branch, null);
    }

    private static SevenZipBranchFilter ReadBranchFilter(int method, byte[] properties) {
        BranchFilterKind kind = method switch {
            X86 => BranchFilterKind.X86,
            Arm => BranchFilterKind.Arm,
            Arm64 => BranchFilterKind.Arm64,
            _ => throw new NotSupportedException("The final 7z filter is unsupported.")
        };
        uint start = 0;
        if (properties.Length != 0) {
            if (method != Arm64 || properties.Length != 4)
                throw new NotSupportedException("The 7z branch filter properties are unsupported.");
            start = SevenZipInput.UInt32At(properties, 0);
            if ((start & 3) != 0)
                throw new NotSupportedException("The 7z ARM64 filter start must be four-byte aligned.");
        }
        return new SevenZipBranchFilter(kind, start);
    }

    internal static void VerifyPackedChecksum(Stream source, uint expected, CancellationToken token) {
        var buffer = new byte[65536];
        uint crc = OfficePngCrc32.Begin();
        int read;
        while ((read = source.Read(buffer, 0, buffer.Length)) != 0) {
            token.ThrowIfCancellationRequested();
            crc = OfficePngCrc32.Append(crc, buffer, 0, read);
        }
        if (OfficePngCrc32.Complete(crc) != expected) throw SevenZipInput.Invalid("The 7z packed stream checksum does not match.");
        source.Position = 0;
    }
}

internal readonly struct SevenZipBranchFilter {
    internal SevenZipBranchFilter(BranchFilterKind kind, uint startOffset) {
        Kind = kind;
        StartOffset = startOffset;
    }

    internal BranchFilterKind Kind { get; }
    internal uint StartOffset { get; }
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
