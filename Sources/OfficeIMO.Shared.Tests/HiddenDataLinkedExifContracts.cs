using System.Text;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Shared.Tests;

public class HiddenDataLinkedExifContracts {
    public static IEnumerable<object[]> LinkedDirectories() =>
        from format in new[] { OfficeImageExportFormat.Jpeg, OfficeImageExportFormat.Png, OfficeImageExportFormat.Webp }
        from link in new[] { "next", "330", "34665", "34853", "34665,40965" }
        select new object[] { format, link };

    [Theory]
    [MemberData(nameof(LinkedDirectories))]
    public void ExifInALinkedDirectoryIsReportedAndRemoved(OfficeImageExportFormat format, string link) {
        byte[] source = WithExif(format, ProvenanceHeifContracts.CreateLinkedExif(link));
        Assert.Contains("Alice", Encoding.ASCII.GetString(source));

        byte[]? output = Clean(source, out OfficeHiddenDataOutcome? outcome);

        Assert.Equal(OfficeHiddenDataOutcome.Removed, outcome);
        Assert.DoesNotContain("Alice", Encoding.ASCII.GetString(output!));
        Assert.Equal((ushort)6, OfficeImageMetadata.Read(output!).GetExifValue(OfficeExifTag.Orientation)?.Value);
        Clean(output!, out outcome);
        Assert.Null(outcome);
    }

    [Theory]
    [InlineData(OfficeImageExportFormat.Jpeg)]
    [InlineData(OfficeImageExportFormat.Png)]
    [InlineData(OfficeImageExportFormat.Webp)]
    public void ExifThatCannotBeReadIsReportedAndKept(OfficeImageExportFormat format) {
        byte[] source = WithExif(format, ProvenanceHeifContracts.CreateLinkedExif("next"));
        source[Encoding.GetEncoding(28591).GetString(source).IndexOf("II*\0", StringComparison.Ordinal) + 5] = 0x7F; // The first directory is outside the profile.
        if (format == OfficeImageExportFormat.Png) {
            int chunk = Encoding.GetEncoding(28591).GetString(source).IndexOf("eXIf", StringComparison.Ordinal);
            int length = source[chunk - 2] << 8 | source[chunk - 1];
            Enumerable.Reverse(BitConverter.GetBytes(OfficeCrc32.Compute(source, chunk, length + 4))).ToArray().CopyTo(source, chunk + 4 + length);
        }

        Assert.Null(Clean(source, out OfficeHiddenDataOutcome? outcome));

        Assert.Equal(OfficeHiddenDataOutcome.Retained, outcome);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void EveryTiffPageIsReportedAndCleaned(bool firstPageIsPrivate) {
        byte[] first = TiffPage(8, 158, firstPageIsPrivate), second = TiffPage(158, 0, isPrivate: true);
        byte[] source = new byte[] { 0x49, 0x49, 42, 0, 8, 0, 0, 0 }.Concat(first).Concat(second).ToArray();

        byte[] output = Clean(source, out OfficeHiddenDataOutcome? outcome)!;

        Assert.Equal(OfficeHiddenDataOutcome.Removed, outcome);
        Assert.DoesNotContain("Alice", Encoding.ASCII.GetString(output));
        List<OfficeImageMetadata> pages = OfficeImageMetadata.ReadTiffPages(output, CancellationToken.None);
        Assert.Equal(2, pages.Count);
        Assert.All(pages, page => Assert.Null(page.GetExifValue(OfficeExifTag.Artist)));
        Assert.True(OfficeRasterImageDecoder.TryDecode(source, out OfficeRasterImage? before));
        Assert.True(OfficeRasterImageDecoder.TryDecode(output, out OfficeRasterImage? after));
        Assert.Equal(before!.GetPixels(), after!.GetPixels());
    }

    [Theory]
    [InlineData(1, true)]
    [InlineData(1, false)]
    [InlineData(2, true)]
    [InlineData(2, false)]
    public void PrivateFieldsOfALinkedTiffImageAreReportedAndKept(int page, bool isPrivate) {
        byte[] source = new byte[] { 0x49, 0x49, 42, 0, 8, 0, 0, 0 }
            .Concat(TiffPage(8, 158, isPrivate: false, page == 1 ? 308 : 0)).Concat(TiffPage(158, 0, isPrivate: false, page == 2 ? 308 : 0))
            .Concat(TiffPage(308, 0, isPrivate)).ToArray();

        Assert.Null(Clean(source, out OfficeHiddenDataOutcome? outcome));

        // A smaller version of the picture without private fields is not a finding.
        Assert.Equal(isPrivate ? OfficeHiddenDataOutcome.Retained : null, outcome);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void PrivateFieldsOnALaterBigTiffPageAreReportedAndKept(bool isPrivate) {
        byte[] source = BigTiff(isPrivate);
        Assert.True(OfficeRasterImageDecoder.TryDecode(source, out _));

        Assert.Null(Clean(source, out OfficeHiddenDataOutcome? outcome));

        Assert.Equal(isPrivate ? OfficeHiddenDataOutcome.Retained : null, outcome);
    }

    [Theory]
    [InlineData(34665)] // EXIF
    [InlineData(34853)] // GPS
    public void PrivateFieldsBehindARepeatedExifLinkAreReportedAndKept(int tag) {
        byte[] page = TiffPage(8, 0, isPrivate: false, subDirectory: 158, extra: (tag, 4, 1, 164));
        page[2 + 9 * 12] = (byte)tag; // The first link leads to an empty directory, the second to the private one.
        page[3 + 9 * 12] = (byte)(tag >> 8);
        byte[] source = new byte[] { 0x49, 0x49, 42, 0, 8, 0, 0, 0 }.Concat(page).Concat(new byte[6]).Concat(TiffPage(164, 0, isPrivate: true)).ToArray();

        Assert.Null(Clean(source, out OfficeHiddenDataOutcome? outcome));

        Assert.Equal(OfficeHiddenDataOutcome.Retained, outcome);
    }

    [Theory]
    [InlineData(-1)] // 0xFFFFFFFF
    [InlineData(158)] // Just past the end.
    [InlineData(157)] // The entry count crosses the end.
    public void TiffWithADamagedPageLinkIsReportedAndKept(int next) {
        byte[] source = new byte[] { 0x49, 0x49, 42, 0, 8, 0, 0, 0 }.Concat(TiffPage(8, next, isPrivate: true)).ToArray();

        Assert.Null(Clean(source, out OfficeHiddenDataOutcome? outcome));

        Assert.Equal(OfficeHiddenDataOutcome.Retained, outcome);
        Assert.Throws<FormatException>(() => OfficeImageMetadata.ReadTiffPages(source, CancellationToken.None));
    }

    [Theory]
    [InlineData(34675, 7, 6)] // Color profile
    [InlineData(282, 5, 1)] // Horizontal resolution
    public void CleaningATiffPageNeverDamagesWhatAnotherKeeps(int tag, int type, int count) {
        byte[] first = TiffPage(8, 158, isPrivate: false, extra: (tag, type, count, 158 + 142)); // Its value is the artist of the second page.
        byte[] source = new byte[] { 0x49, 0x49, 42, 0, 8, 0, 0, 0 }.Concat(first).Concat(TiffPage(158, 0, isPrivate: true)).ToArray();

        Assert.Null(Clean(source, out OfficeHiddenDataOutcome? outcome));

        Assert.Equal(OfficeHiddenDataOutcome.Retained, outcome);
    }

    /// <summary>Two one-pixel grayscale pages, the second with an optional artist.</summary>
    private static byte[] BigTiff(bool isPrivate) {
        using var stream = new MemoryStream();
        using var writer = new BinaryWriter(stream);
        writer.Write(new byte[] { 0x49, 0x49, 43, 0, 8, 0, 0, 0 });
        writer.Write(16L);
        foreach (bool last in new[] { false, true }) {
            var entries = new List<(int Tag, int Type, long Count, long Value)> {
                (256, 3, 1, 1), (257, 3, 1, 1), (258, 3, 1, 8), (259, 3, 1, 1), (262, 3, 1, 1), (273, 4, 1, 8), (277, 3, 1, 1), (278, 3, 1, 1), (279, 4, 1, 1)
            };
            if (last && isPrivate) entries.Add((315, 2, 6, BitConverter.ToInt64(Encoding.ASCII.GetBytes("Alice\0\0\0"), 0)));
            long next = stream.Position + 8 + entries.Count * 20 + 8;
            writer.Write((long)entries.Count);
            foreach ((int tag, int type, long count, long value) in entries) {
                writer.Write((ushort)tag);
                writer.Write((ushort)type);
                writer.Write(count);
                writer.Write(value);
            }
            writer.Write(last ? 0L : next);
        }
        return stream.ToArray();
    }

    /// <summary>A one-pixel grayscale page of 150 bytes, with the pixel and the optional artist after its directory.</summary>
    private static byte[] TiffPage(int offset, int next, bool isPrivate, int subDirectory = 0, (int Tag, int Type, int Count, int Value)? extra = null) {
        var entries = new List<(int Tag, int Type, int Count, int Value)> {
            (256, 3, 1, 1), (257, 3, 1, 1), (258, 3, 1, 8), (259, 3, 1, 1), (262, 3, 1, 1), (273, 4, 1, offset + 140), (277, 3, 1, 1), (278, 3, 1, 1), (279, 4, 1, 1)
        };
        if (isPrivate) entries.Add((315, 2, 6, offset + 142));
        if (subDirectory != 0) entries.Add((330, 4, 1, subDirectory));
        if (extra != null) entries.Add(extra.Value);
        var page = new List<byte>(BitConverter.GetBytes((ushort)entries.Count));
        foreach ((int tag, int type, int count, int value) in entries) {
            page.AddRange(BitConverter.GetBytes((ushort)tag));
            page.AddRange(BitConverter.GetBytes((ushort)type));
            page.AddRange(BitConverter.GetBytes(count));
            page.AddRange(BitConverter.GetBytes(value));
        }
        page.AddRange(BitConverter.GetBytes(next));
        page.AddRange(new byte[140 - page.Count]);
        page.AddRange(new byte[] { 90, 0 });
        page.AddRange(isPrivate ? Encoding.ASCII.GetBytes("Alice\0") : new byte[6]);
        page.AddRange(new byte[150 - page.Count]);
        return page.ToArray();
    }

    private static byte[] WithExif(OfficeImageExportFormat format, byte[] exif) => OfficeImageMetadata.Apply(
        OfficeRasterImageEncoder.Encode(new OfficeRasterImage(8, 8, OfficeColor.CornflowerBlue), format), new OfficeImageMetadata { ExifProfile = exif });

    private static byte[]? Clean(byte[] source, out OfficeHiddenDataOutcome? outcome) {
        var collector = new OfficeHiddenDataCollector("probe", new OfficeHiddenDataOptions { Kinds = OfficeHiddenDataKinds.ImageMetadata });
        byte[]? output = OfficeHiddenDataAssets.ProcessImage(source, "photo", collector);
        outcome = collector.Build().GetFindings(OfficeHiddenDataKinds.ImageMetadata).SingleOrDefault()?.Outcome;
        return output;
    }
}
