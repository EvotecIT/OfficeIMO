using OfficeIMO.Archives.SevenZip;

namespace OfficeIMO.Archives.Compression;

/// <summary>Reads the two LZMA1 containers that delimit one raw range stream.</summary>
internal static class LzmaMemberDecoder {
    private const int PropertySize = 5;
    private const int AloneHeaderSize = PropertySize + 8;
    private const long MaximumWindow = 512L * 1024 * 1024;
    internal const ushort ZipEndMarker = 2;
    /// <summary>The ZIP header of version, property size and properties, then the five bytes that start a range coder.</summary>
    private const int SmallestZipMember = 4 + PropertySize + 5;

    private static readonly byte[] DefaultProperties = { 0x5d, 0, 0, 0, 0 };

    internal static long DecodeZip(Stream source, Stream destination, long decodedSize, ushort flags,
        string lengthLimitName, ArchiveLimits limits, ArchiveBlockBudget budget, CancellationToken token) {
        // libarchive writes an empty member as an end marker alone, too short to have the properties in front of it. They
        // don't affect how the marker is coded, so any valid ones read it.
        if (decodedSize == 0 && (flags & ZipEndMarker) != 0 && source.Length - source.Position < SmallestZipMember)
            return Decode(source, destination, DefaultProperties, 0, 0, lengthLimitName, LzmaEndMode.RequireMarker, limits, budget, token);
        var prefix = new byte[4];
        ReadHeader(source, prefix, token);
        int size = ArchiveLittleEndian.Read16(prefix, 2);
        if (size > source.Length - source.Position)
            throw ArchiveCorruption.Create("The ZIP LZMA properties exceed the compressed member extent.");
        // The SDK version bytes describe the producer. This reader admits the five-byte property layout.
        if (size != PropertySize) throw ArchiveCorruption.Create("A ZIP LZMA member requires five property bytes.");
        var properties = new byte[PropertySize];
        ReadHeader(source, properties, token);
        var end = (flags & ZipEndMarker) != 0 ? LzmaEndMode.RequireMarker : LzmaEndMode.NoMarker;
        // ZIP already reserved the compressed and decoded work and the full declared expansion.
        return Decode(source, destination, properties, decodedSize, decodedSize, lengthLimitName, end, limits, budget, token);
    }

    internal static long DecodeAlone(Stream source, Stream destination, ArchiveLimits limits, ArchiveBlockBudget budget,
        CancellationToken token, long? containerMaximum = null, string? containerLimitName = null) {
        // Inside a container the decoded bytes are not a member of their own.
        if (containerMaximum == null) limits.Operation.AdmitEntries(1);
        var header = new byte[AloneHeaderSize];
        ReadHeader(source, header, token);
        ulong declared = ArchiveLittleEndian.Read64(header, PropertySize);
        bool entryLimit = containerMaximum == null && limits.Entry < limits.Expanded;
        long maximum = containerMaximum ?? (entryLimit ? limits.Entry : limits.Expanded);
        string name = containerLimitName ?? (entryLimit ? nameof(ArchiveReaderOptions.MaxEntryBytes) : nameof(ArchiveDecompressionOptions.MaxExpandedBytes));
        long? known = null;
        if (declared != ulong.MaxValue) {
            if (declared > (ulong)maximum) throw ArchiveLimits.Exceeded(name, maximum);
            known = (long)declared;
        }
        budget.Charge(0, source.Length);
        if (known is long length) budget.Charge(length, length);
        var end = known.HasValue ? LzmaEndMode.OptionalMarker : LzmaEndMode.RequireMarker;
        return Decode(source, destination, header, known, maximum, name, end, limits, budget, token);
    }

    private static long Decode(Stream source, Stream destination, byte[] properties, long? knownSize, long maximumOutput,
        string lengthLimitName, LzmaEndMode endMode, ArchiveLimits limits, ArchiveBlockBudget budget, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        if (properties[0] > 224) throw ArchiveCorruption.Create("The LZMA model property is outside the defined range.");
        uint dictionary = Math.Max(4096u, ArchiveLittleEndian.Read32(properties, 1));
        ArchiveLimits.Check(dictionary, Math.Min(limits.Window, MaximumWindow), nameof(ArchiveDecompressionOptions.MaxWindowBytes));
        var sink = new MemberSink(destination, maximumOutput, lengthLimitName, token);
        var decoder = LzmaFolderDecoder.CreateStreaming(dictionary, sink, budget);
        try {
            decoder.DecodeLzmaMember(source, properties[0], knownSize, endMode, budget, token);
            return sink.Written;
        } catch (Exception corruption) when ((corruption is InvalidDataException or OfficeInvalidFileException) && !sink.DestinationFailed) {
            token.ThrowIfCancellationRequested();
            throw;
        }
    }

    private static void ReadHeader(Stream source, byte[] header, CancellationToken token) {
        int offset = 0;
        while (offset < header.Length) {
            token.ThrowIfCancellationRequested();
            int count = source.Read(header, offset, header.Length - offset);
            token.ThrowIfCancellationRequested();
            if (count == 0) throw ArchiveCorruption.Create("The LZMA member header is truncated.");
            offset += count;
        }
    }

    private sealed class MemberSink(Stream destination, long maximum, string limitName, CancellationToken token) : LzmaOutputSink {
        internal override long MaximumTotal => maximum;

        internal override void Admit(long total) => ArchiveLimits.Check(total, maximum, limitName);

        protected override void Consume(byte[] buffer, int offset, int count) =>
            WriteDestination(destination, buffer, offset, count, token);
    }
}
