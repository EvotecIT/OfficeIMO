using System.Data;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;
using OfficeIMO.Legacy;
using OfficeIMO.Reporting.Crystal;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void SavedPictureLookupPreservesBinaryValuesAndNullsAcrossRowBatches() {
        var image = Thumbnail();
        using var rows = ReadSavedPictures(image);
        Assert.Equal(513, rows.Rows.Count);
        Assert.Equal(typeof(string), rows.Columns[11].DataType);
        Assert.Equal(Convert.ToBase64String(image), rows.Rows[0][11]);
        Assert.Equal(DBNull.Value, rows.Rows[511][11]);
        Assert.Equal(512, rows.Rows[512][0]);
        Assert.Equal("AB", rows.Rows[512][1]);
        Assert.Equal(rows.Rows[0][11], rows.Rows[512][11]);
        Assert.Equal("A", rows.Rows[512][12]);
    }

    [Theory]
    [InlineData("ordinal")]
    [InlineData("locator")]
    [InlineData("marker")]
    [InlineData("presence")]
    [InlineData("image")]
    [InlineData("descriptor")]
    [InlineData("width")]
    public void SavedPictureCorruptionIsRejected(string damage) =>
        Assert.Throws<InvalidDataException>(() => ReadSavedPictures(Thumbnail(), damage));

    [Theory]
    [InlineData("boundary")]
    [InlineData("suffix")]
    public void SavedPictureRowsRejectDirectoriesThatOmitFieldText(string damage) =>
        Assert.Throws<InvalidDataException>(() => ReadSavedPictures(Thumbnail(), damage));

    [Fact]
    public void SavedPictureChargesAllDecodedPixelsIncludingRepeatedReferences() {
        using var rows = ReadSavedPictures(Thumbnail(), pixels: 32);
        Assert.Equal(513, rows.Rows.Count);
        Assert.Throws<OfficeInspectionResourceLimitException>(() => ReadSavedPictures(Thumbnail(), pixels: 31));
    }

    [Fact]
    public void SavedPictureChargesEachBase64ValueAndTheSharedLookup() {
        var image = Thumbnail();
        int characters = 2 * Convert.ToBase64String(image).Length + 513 * 3 + 13 * 3 + 3;
        int bytes = 3 * 18 + 513 * (58 + 12 + 4) + image.Length + 8 + 2 * 4 * 4 * 4;
        using var rows = ReadSavedPictures(image, chars: characters, bytes: bytes);
        Assert.Equal(513, rows.Rows.Count);
        Assert.Throws<OfficeInspectionResourceLimitException>(() => ReadSavedPictures(image, chars: characters - 1));
        Assert.Throws<OfficeInspectionResourceLimitException>(() => ReadSavedPictures(image, bytes: bytes - 1));
    }

    private static byte[] Thumbnail() =>
        OfficeRasterImageEncoder.Encode(new OfficeRasterImage(4, 4, new OfficeColor(7, 42, 141)), OfficeImageExportFormat.Png);

    private static DataTable ReadSavedPictures(byte[] png, string damage = "", int chars = 65536, int bytes = 65536, int pixels = 65536) {
        static byte[] Little(int value) => Enumerable.Reverse(Dword(value)).ToArray();
        static byte[] Encode(byte[] data, int first, int second, int third, int ordinal = 0) =>
            Encrypt(OfficeZlibCodec.Compress(data), SyntheticFormatKey, [.. Little(first), .. Little(second), .. Little(third), .. Little(ordinal)]);
        static byte[] Header(byte kind, int count, int width, int capacity) =>
            [kind, 0, .. Little(count), .. Little(width), .. Little(capacity), .. new byte[4 + 2 * count]];
        byte[] Batch(int count, int width, int offset, int length) =>
            Saved(0x6d, Dword(count), Dword(width), Dword(offset), Dword(length),
                width == 58 ? [.. Word(6), .. Dword(damage == "boundary" ? 8 : 12),
                    .. Dword(damage == "suffix" ? 2035 : 2036), .. Dword(damage == "boundary" ? 8 : 12), .. Dword(2044), .. Dword(4), .. Dword(54), .. new byte[10]] : new byte[12]);

        var fields = new List<byte>(Record(0x64, Word(14), new byte[3]));
        var metadata = new List<byte>();
        for (int i = 0; i < 13; i++) {
            var name = i.ToString(System.Globalization.CultureInfo.InvariantCulture);
            var reference = Reference("T." + name, 0, i);
            int width = i == 1 ? 6 : 1994;
            fields.AddRange(i is 1 or 12 ? Record(0x73, Record(0x72, Record(0x71, Name(name), [11],
                Word(width / 2), [0, 0, 0, 1, 0, 0, 0], Word(width))))
                : Field(name, i switch {
                    2 => CrystalSavedFieldType.Int16, 11 => CrystalSavedFieldType.Picture, _ => CrystalSavedFieldType.Int32
                }));
            if (i == 11) {
                fields.AddRange(Record(0xb1, Record(0xae), reference, Word(60), Word(60), [0, 0, 1, 17, 0, 1, 0, 0, 1, 17]));
            } else {
                var binding = Record(0x29, reference);
                binding[3] = 1;
                fields.AddRange(binding);
            }
            metadata.AddRange(Saved(7, Saved(0x41, Saved(0x40, reference, Word(i == 11 ? 65535 : i == 12 ? 11 : i)),
                Word(i), Word(i == 2 ? 12 : 2 + 4 * i))));
        }

        // Two 2,048-byte row batches share one picture directory. Only the first and last rows use the image.
        var first = new List<byte>(Header(2, 512, 2048, 1000));
        var last = new List<byte>(Header(2, 1, 2048, 1000));
        var descriptors = new List<byte>(Header(3, 513, 12, 853));
        for (int i = 0; i <= 512; i++) {
            bool hasImage = i == 0 || i == 512;
            byte presence = hasImage && !(i == 512 && damage == "presence") ? (byte)31 : (byte)23;
            (i < 512 ? first : last).AddRange([255, presence, .. Little(i), 65, 0, 66, 0, .. new byte[36],
                .. Little(i == 512 && damage == "locator" ? 1 : 0), 65, 0, 0, 0, .. Little(i == 512 && damage == "ordinal" ? 0 : i)]);
            descriptors.AddRange([.. Little(i == 512 && damage == "marker" ? 11 : 17),
                .. Little(hasImage ? 0 : png.Length + 4), .. Little(!hasImage ? 0 : i == 512 && damage == "descriptor" ? 2 : png.Length)]);
        }
        byte[] left = Encode(first.ToArray(), 1000, 512, 2048);
        byte[] right = Encode(last.ToArray(), 1000, 1, 2048, 1);
        byte[] index = Encode(descriptors.ToArray(), 853, 513, 12);
        if (damage == "image") png[0] = 0;
        byte[] payload = Encode([.. Little(png.Length), .. png, .. Little(0)], 1, 12, 12);
        byte[] empty = [.. Dword(0), 8, .. new byte[9]];
        int end = left.Length + right.Length;
        metadata.AddRange(Saved(0x2d, Word(damage == "width" ? 2047 : 2048), Word(1), Word(0), Dword(513), new byte[12],
            Dword(3), Word(0x900), Dword(4), Word(0x900), Dword(0), Word(0x900), Dword(0), Word(0x900), Word(0),
            Dword(0), Dword(end + index.Length), new byte[20], Dword(payload.Length), new byte[8],
            Word(3), Word(0), Word(0), Word(1), Batch(512, 58, 0, left.Length), Batch(1, 58, left.Length, right.Length),
            Batch(513, 12, end, index.Length), Batch(513, 0, 0, payload.Length), empty, empty));
        if (damage == "") CrystalSavedIndexCatalog.ValidateUnsupportedLayout(fields.ToArray(), metadata.ToArray(), new LegacyImportLimits(), default);
        var catalog = CrystalSavedIndexCatalog.Read(fields.ToArray(), metadata.ToArray(), new LegacyImportLimits(), default);
        using var stream = new MemoryStream([.. left, .. right, .. index]);
        using var values = new MemoryStream(payload);
        return CrystalSavedIndex.Read(stream, catalog, SyntheticFormatKey, new LegacyImportLimits {
            MaxTextCharacters = chars, MaxResourceBytes = bytes, MaxImagePixels = pixels
        }, 0, default, memoStream: values);
    }
}
