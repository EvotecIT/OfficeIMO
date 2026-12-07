using System.Text;
using OfficeIMO.Reporting.Crystal;

namespace OfficeIMO.Reporting.Tests;

public sealed class CrystalSavedIndexTests {
    // The batches use a synthetic zero key, two 65-byte rows and a 16-field catalog.
    // Field10 stores zero in row one and has its presence bit cleared in row two.
    private const string WideBatch =
        "PENj7fknlwbPypdaYRG8DfiT/mCcBTt78qG6IW7izCs0rXc9Gteo68oJ5JFd23+VSv+WHLsp9RgayjpqTe2URzgoZ7F0p1QvHUVcr/aX3u469EN+uvAkg7zWnpA=";
    // Set one reserved bit in the third presence byte of row two.
    private const string InvalidWideBatch =
        "PENj7fknkAbLCqdIqKVzbyzCOh1ERZDYFVpIFbxVZHp4cdDhIzUrLX8UUWQXHWiuCJa3aAZOB6eaOQ92bt7em0ciiIhXPyXHDiuI7CSaUYxLOnXWNDbUKrXH3GbZ8og=";
    // Store a nonzero payload in the absent Field10 slot.
    private const string AbsentIntegerWithPayload =
        "PENj7fsnkAbLypdIhp8cZfnc6xMr+BjH28CApyWXZKTmgmbViKQusJC7hcnmVABq1UTo6984mmRSMOxyilD7cgr3Mus1zEC3DIqsFxKRZpRzPSA2TmUGCFg/q8uQS9Q=";
    // Two 67-byte rows with an uncompressed six-byte string and a second string compacted from twelve to four bytes.
    private const string SparseStringBatch =
        "MkIIc9AP+jGXOD0gcNerSNj3lJfyHR7eywBilyS6krCuIetntYv1/To1III93O459ASPoQ96tm6tTkpZgvWvHPeYjctQ7sz+UHOfU88fcOJkocKvQATmkz5G49RRx9YNqBZCZjw=";
    // A compacted 512-byte string slot and a date present in the first row and absent in the second.
    private const string ExtendedStringAndDateBatch =
        "uevdWC13nsJJjHnwvu9kCDbNyoivbLVH1SnUFxe888jUnpMyCSIorH4KyY2Ny9sGAPCn63fFzV+U5oiMvpCg8AF+PyoJxtGBcg==";
    private const string AbsentDateWithPayload =
        "uevdWC13nsJJjHnwvu9kCDbNyoivbLVH1SnUFxe888jUnpMyCSIorH4KyY2Ny9sGAPCn63fFzV+U5oiMvpCPRK/yVlmk+GnFgQmb";
    // Two nine-byte Number rows: stored zero, then a cleared presence bit with zero or a negative-zero sign bit.
    private const string NullableNumberBatch = "Dx57u5PmxdXcoXcbo49ossadLfLNfZDS";
    private const string AbsentNumberWithPayload = "Dx57u5PmxdXcoXcbo49ossadJejQ7J8pIA==";

    // Two 25-byte rows with a compacted string and a trailing duplicate of the visible Currency slot.
    private const string MirroredCurrencyBatch = "Sj/PzA0/W6gQIcN9Nk/spSoEiYaH9IfmmCw2NNt0nUpeRNJZBDX6i3X4RM3Wl0/BDQ==";
    private const string DivergentCurrencyBatch = "Sj/PzA0/W6gQIcN9Nk/spSoEiYaH9IfmmCw2NNt0nUpeRNJZBDXmHiJ522vXbUMaeFxy";
    private const string AbsentMirrorWithPayload = "Sj/PzA0/W6gQIcN9Nk/spSoEiYaH9IfmmCw2NNvMlFhnlP9NhVpysrtgOEKtM1B0ag==";
    private const string MirrorWithUnexpectedFlag = "Sj/PzA0/W6gQIcN9Nk/spSoEiYaH9IfmmCw2NNvMVAaK2LJLasf8BwCqKB6XkocNNbg=";
    private const string MirrorWithoutPresentCurrency = "Sj/PzA0/W6gQIcN9Nk/spSoEiYaH9IfmmCw2NNvMVA/TjYqW9W+KgVdRyxle8JTz/A==";
    private const string OrdinaryCurrencyWithPadding = "Sj/PzA0/W6gQIcN9Nk/sZXcqBTFUJ2rFLjOCFbjLX45gGehWrPhduBTZqLvEosGq";
    private const string MirrorAfterOrdinaryRow = "Sj/PzA0/W6gQIcN9Nk/sZXcqBTFUJ2rFLjOCFchYxJIK611U+6A/r/2yJdMJ7EKRGw==";
    private const string CurrencyMirrorWithTwoStrings = "LvhgQCs5VkeGET8wnujaKRTjEEkt7fY6E9uVQ+L9qLlGKdmUMsBpo9OUzDmg8wmMq7vVJdc3GVo=";

    [Theory]
    [InlineData(MirroredCurrencyBatch)]
    [InlineData(OrdinaryCurrencyWithPadding)]
    public void ReadsSavedCurrencyWithAMirrorOrOrdinaryPaddingWithoutExposingAnExtraColumn(string encoded) {
        using var stream = new MemoryStream(Convert.FromBase64String(encoded));
        var limits = new OfficeLegacyImportLimits();
        var catalog = CreateCurrencyMirrorCatalog((int)stream.Length, limits, declareProjection: true);
        using var rows = CrystalSavedIndex.Read(stream, catalog, new byte[16], limits, 0, default);

        Assert.Equal(2, rows.Columns.Count);
        Assert.Equal(typeof(decimal), rows.Columns["Table.Amount"]!.DataType);
        Assert.Equal(2, rows.Rows.Count);
        Assert.Equal((2294.55m, "AL"), ((decimal)rows.Rows[0][0], (string)rows.Rows[0][1]));
        Assert.Equal((-49.49m, "BE"), ((decimal)rows.Rows[1][0], (string)rows.Rows[1][1]));
    }

    [Theory]
    [InlineData(MirroredCurrencyBatch, false, "field-presence bitmap")]
    [InlineData(DivergentCurrencyBatch, true, "Currency mirror")]
    [InlineData(AbsentMirrorWithPayload, true, "Currency mirror")]
    [InlineData(MirrorWithUnexpectedFlag, true, "field-presence bitmap")]
    [InlineData(MirrorWithoutPresentCurrency, true, "Currency mirror")]
    [InlineData(MirrorAfterOrdinaryRow, true, "Currency mirror")]
    public void RejectsSavedCurrencyMirrorsWithUnqualifiedBindingsOrRowValues(string encoded, bool declareProjection, string reason) {
        using var stream = new MemoryStream(Convert.FromBase64String(encoded));
        var limits = new OfficeLegacyImportLimits();
        var catalog = CreateCurrencyMirrorCatalog((int)stream.Length, limits, declareProjection);
        var error = Assert.Throws<NotSupportedException>(() => CrystalSavedIndex.Read(stream, catalog, new byte[16], limits, 0, default));
        Assert.Contains(reason, error.Message);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SavedCurrencyMirrorRequiresTheDeclaredStringBoundariesAndSuffixes(bool inconsistentDirectory) {
        using var stream = new MemoryStream(Convert.FromBase64String(CurrencyMirrorWithTwoStrings));
        var limits = new OfficeLegacyImportLimits();
        var catalog = CreateCurrencyMirrorCatalog((int)stream.Length, limits, declareProjection: true, additionalString: true,
            inconsistentDirectory: inconsistentDirectory);
        if (inconsistentDirectory) {
            var error = Assert.Throws<NotSupportedException>(() => CrystalSavedIndex.Read(stream, catalog, new byte[16], limits, 0, default));
            Assert.Contains("Currency mirror string directory", error.Message);
        } else {
            using var rows = CrystalSavedIndex.Read(stream, catalog, new byte[16], limits, 0, default);
            Assert.Equal(new[] { "CAT", "CAT" }, rows.Rows.Cast<System.Data.DataRow>().Select(row => Assert.IsType<string>(row["Table.Category"])));
        }
    }

    private static CrystalSavedIndexCatalog CreateCurrencyMirrorCatalog(int compressedLength, OfficeLegacyImportLimits limits, bool declareProjection,
        bool additionalString = false, bool inconsistentDirectory = false) {
        byte[] definition = [
            .. Frame(0x73, 0x0700, Frame(0x72, 0x0700, Frame(0x71, 0x0700, Name("Amount"), [7]))),
            .. StringDeclaration("Region"),
            .. additionalString ? StringDeclaration("Category") : [],
            .. declareProjection ? Frame(0x81, 0x0700, Frame(0x71, 0x0700, Name("Projected amount"),
                [7, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8]), Name("`Table`.`Amount`"), new byte[4]) : []
        ];
        int recordWidth = additionalString ? 33 : 27;
        int packedWidth = recordWidth - 2;
        int[] columns = !additionalString ? [15, 12, 13]
            : inconsistentDirectory ? [13, 18, 13, 21, 12, 19] : [15, 18, 13, 19, 12, 19];
        byte[] batch = Frame(0x6d, 0x0800, Int32(2), Int32(packedWidth), Int32(0), Int32(compressedLength), UInt16(columns.Length),
            columns.SelectMany(Int32).ToArray());
        byte[] catalog = [
            .. FieldReference("Table.Amount", 0, 1), .. FieldReference("Table.Region", 1, 9),
            .. additionalString ? FieldReference("Table.Category", 2, 15) : [],
            .. Frame(0x2d, 0x0701, UInt16(recordWidth), new byte[4], Int32(2), new byte[12], Int32(0),
                new byte[26], Int32(compressedLength), new byte[32], UInt16(1), new byte[6], batch)
        ];
        return CrystalSavedIndexCatalog.Read(definition, catalog, limits, default);

        static byte[] StringDeclaration(string field) => Frame(0x73, 0x0700, Frame(0x72, 0x0700, Frame(0x71, 0x0700,
            Name(field), [11, .. UInt16(3), 0, 0, 0, 1, 0, 0, 0, .. UInt16(6)])));

        static byte[] FieldReference(string field, int ordinal, int offset) => Frame(0x07, 0x0701,
            Frame(0x41, 0x0701, Frame(0x40, 0x0701, Name(field), [0], UInt16(ordinal), UInt16(ordinal)), [0, 0], UInt16(offset)));
    }

    [Fact]
    public void ReadsSecondPresenceByteNullsAndPreservesSignedIntegers() {
        var limits = new OfficeLegacyImportLimits();
        using var stream = new MemoryStream(Convert.FromBase64String(WideBatch));
        var catalog = CreateCatalog((int)stream.Length, limits);
        using var rows = CrystalSavedIndex.Read(stream, catalog, new byte[16], limits, 0, default);

        Assert.Equal(16, rows.Columns.Count);
        Assert.Equal(2, rows.Rows.Count);
        Assert.Equal(typeof(short), rows.Columns["Table.Field15"]!.DataType);
        Assert.Equal((short)-1, Assert.IsType<short>(rows.Rows[0]["Table.Field15"]));
        Assert.Equal(short.MinValue, Assert.IsType<short>(rows.Rows[1]["Table.Field15"]));
        Assert.Equal("ok", rows.Rows[0]["Table.Field8"]);
        Assert.True(rows.Rows[1].IsNull("Table.Field8"));
        Assert.Equal(typeof(int), rows.Columns["Table.Field10"]!.DataType);
        Assert.Equal(0, Assert.IsType<int>(rows.Rows[0]["Table.Field10"]));
        Assert.True(rows.Rows[1].IsNull("Table.Field10"));
        Assert.Equal(119, rows.Rows[1]["Table.Field9"]);
        Assert.Equal(124, rows.Rows[1]["Table.Field14"]);
    }

    [Fact]
    public void RejectsNonzeroPayloadForAnAbsentSavedInteger() {
        var limits = new OfficeLegacyImportLimits();
        using var stream = new MemoryStream(Convert.FromBase64String(AbsentIntegerWithPayload));
        var catalog = CreateCatalog((int)stream.Length, limits);
        var error = Assert.Throws<NotSupportedException>(() =>
            CrystalSavedIndex.Read(stream, catalog, new byte[16], limits, 0, default));
        Assert.Contains("unqualified payload data", error.Message);
    }

    [Fact]
    public void RejectsReservedBitsBeyondTheSixteenthSavedField() {
        var limits = new OfficeLegacyImportLimits();
        using var stream = new MemoryStream(Convert.FromBase64String(InvalidWideBatch));
        var catalog = CreateCatalog((int)stream.Length, limits);
        var error = Assert.Throws<NotSupportedException>(() =>
            CrystalSavedIndex.Read(stream, catalog, new byte[16], limits, 0, default));
        Assert.Contains("field-presence bitmap", error.Message);
    }

    [Fact]
    public void ReadsUncompressedStringsOmittedFromTheColumnDirectory() {
        var limits = new OfficeLegacyImportLimits();
        using var stream = new MemoryStream(Convert.FromBase64String(SparseStringBatch));
        var catalog = CreateCatalog((int)stream.Length, limits, packedWidth: 67, sparseStrings: true);
        using var rows = CrystalSavedIndex.Read(stream, catalog, new byte[16], limits, 0, default);

        Assert.Equal(2, rows.Rows.Count);
        Assert.Equal("α", rows.Rows[0]["Table.Field6"]);
        Assert.Equal("βc", rows.Rows[1]["Table.Field6"]);
        Assert.Equal("ok", rows.Rows[0]["Table.Field8"]);
        Assert.True(rows.Rows[1].IsNull("Table.Field8"));
        Assert.Equal(119, rows.Rows[1]["Table.Field9"]);
        Assert.Equal(short.MinValue, Assert.IsType<short>(rows.Rows[1]["Table.Field15"]));
    }

    [Fact]
    public void ReadsCompactedExtendedStringsAndKeepsAbsentDatesNull() {
        var limits = new OfficeLegacyImportLimits();
        using var stream = new MemoryStream(Convert.FromBase64String(ExtendedStringAndDateBatch));
        var catalog = CreateCatalog((int)stream.Length, limits, packedWidth: 71, sparseStrings: true, extendedStringAndDate: true);
        using var rows = CrystalSavedIndex.Read(stream, catalog, new byte[16], limits, 0, default);

        Assert.Equal(2, rows.Rows.Count);
        Assert.Equal("α", rows.Rows[1]["Table.Field6"]);
        Assert.Equal("Z", rows.Rows[1]["Table.Field8"]);
        Assert.Equal(new DateTime(2001, 5, 26), Assert.IsType<DateTime>(rows.Rows[0]["Table.Field9"]));
        Assert.True(rows.Rows[1].IsNull("Table.Field9"));
        Assert.Equal(short.MinValue, rows.Rows[1]["Table.Field15"]);
    }

    [Theory]
    [InlineData(0)]
    [InlineData(-2)]
    public void FullStringDirectoryMustMatchTheExtendedStringBoundary(int boundaryAdjustment) {
        var limits = new OfficeLegacyImportLimits();
        using var stream = new MemoryStream(Convert.FromBase64String(ExtendedStringAndDateBatch));
        CrystalSavedIndexCatalog Create() => CreateCatalog((int)stream.Length, limits, packedWidth: 71, sparseStrings: true,
            extendedStringAndDate: true, boundaryAdjustment: boundaryAdjustment, fullStringDirectory: true);
        if (boundaryAdjustment != 0) {
            var error = Assert.Throws<NotSupportedException>(Create);
            Assert.Contains("packed column metadata layout", error.Message);
            return;
        }

        using var rows = CrystalSavedIndex.Read(stream, Create(), new byte[16], limits, 0, default);
        Assert.Equal("α", rows.Rows[1]["Table.Field6"]);
        Assert.Equal("Z", rows.Rows[1]["Table.Field8"]);
    }

    [Fact]
    public void RejectsNonzeroPayloadForAnAbsentDate() {
        var limits = new OfficeLegacyImportLimits();
        using var stream = new MemoryStream(Convert.FromBase64String(AbsentDateWithPayload));
        var catalog = CreateCatalog((int)stream.Length, limits, packedWidth: 71, sparseStrings: true, extendedStringAndDate: true);

        var error = Assert.Throws<NotSupportedException>(() => CrystalSavedIndex.Read(stream, catalog, new byte[16], limits, 0, default));

        Assert.Contains("unqualified payload data", error.Message);
    }

    [Theory]
    [InlineData(NullableNumberBatch, false)]
    [InlineData(AbsentNumberWithPayload, true)]
    public void ReadsAnAbsentNumberOnlyWhenTheWholeSlotIsZero(string encoded, bool hasHiddenPayload) {
        using var stream = new MemoryStream(Convert.FromBase64String(encoded));
        var limits = new OfficeLegacyImportLimits();
        const int rowWidth = 9;
        int length = (int)stream.Length;
        byte[] definition = Frame(0x73, 0x0700, Frame(0x72, 0x0700, Frame(0x71, 0x0700, Name("Amount"), [6])));
        byte[] field = Frame(0x40, 0x0701, Name("Table.Amount"), [0], UInt16(0), UInt16(0));
        byte[] batch = Frame(0x6d, 0x0800, Int32(2), Int32(rowWidth), Int32(0), Int32(length), UInt16(0));
        var catalog = CrystalSavedIndexCatalog.Read(definition, [
            .. Frame(0x07, 0x0701, Frame(0x41, 0x0701, field, [0, 0], UInt16(1))),
            .. Frame(0x2d, 0x0701, UInt16(rowWidth), new byte[4], Int32(2), new byte[12], Int32(0),
                new byte[26], Int32(length), new byte[32], UInt16(1), new byte[6], batch)
        ], limits, default);

        if (hasHiddenPayload) {
            var failure = Assert.Throws<NotSupportedException>(() => CrystalSavedIndex.Read(stream, catalog, new byte[16], limits, 0, default));
            Assert.Contains("unqualified payload data", failure.Message);
        } else {
            using var rows = CrystalSavedIndex.Read(stream, catalog, new byte[16], limits, 0, default);
            Assert.Equal(0d, Assert.IsType<double>(rows.Rows[0]["Table.Amount"]));
            Assert.True(rows.Rows[1].IsNull("Table.Amount"));
        }
    }

    [Theory]
    [InlineData(512)]
    [InlineData(128)]
    public void ReportsAnExtendedStringWithoutAnExplicitBoundaryAsUnsupported(int inlineWidth) {
        int length = Convert.FromBase64String(ExtendedStringAndDateBatch).Length;
        var error = Assert.Throws<NotSupportedException>(() => CreateCatalog(length, new OfficeLegacyImportLimits(),
            packedWidth: 71, sparseStrings: true, extendedStringAndDate: true, omitExtendedBoundary: true, extendedInlineWidth: inlineWidth));
        Assert.Contains("packed column metadata layout", error.Message);
    }

    [Fact]
    public void RejectsACompactedStringBoundaryThatDisagreesWithItsDeclaration() {
        int length = Convert.FromBase64String(SparseStringBatch).Length;
        var error = Assert.Throws<InvalidDataException>(() => CreateCatalog(length, new OfficeLegacyImportLimits(),
            packedWidth: 67, sparseStrings: true, boundaryAdjustment: 2));
        Assert.Contains("packed boundaries", error.Message);
    }

    [Fact]
    public void ReportsAnUnrecognizedColumnTrailerWithoutInterpretingItsMetadata() {
        int length = Convert.FromBase64String(SparseStringBatch).Length;
        var error = Assert.Throws<NotSupportedException>(() => CreateCatalog(length, new OfficeLegacyImportLimits(),
            packedWidth: 67, sparseStrings: true, boundaryAdjustment: int.MinValue, trailerMarker: 1));
        Assert.Contains("packed column metadata layout", error.Message);
    }

    [Fact]
    public void ReportsAnUnsupportedWideColumnDirectoryWithoutTreatingItsBoundsAsCorrupt() {
        int compressedLength = Convert.FromBase64String(WideBatch).Length;
        var error = Assert.Throws<NotSupportedException>(() =>
            CreateCatalog(compressedLength, new OfficeLegacyImportLimits(), packedColumnValues: 0));
        Assert.Contains("packed column metadata layout", error.Message);
    }

    [Theory]
    [InlineData(0, 1, 0, "invalid batch bounds")]
    [InlineData(0, 65, 1, "do not cover the declared stream span")]
    [InlineData(1, 65, 0, "exceeds its payload bounds")]
    public void RejectsMalformedWideBoundsBeforeClassifyingAnUnsupportedColumnDirectory(
        int packedColumnValues, int packedWidth, int spanAdjustment, string message) {
        int compressedLength = Convert.FromBase64String(WideBatch).Length;
        var error = Assert.Throws<InvalidDataException>(() => CreateCatalog(compressedLength, new OfficeLegacyImportLimits(),
            packedColumnValues, packedWidth, spanAdjustment));
        Assert.Contains(message, error.Message);
    }

    private static CrystalSavedIndexCatalog CreateCatalog(int compressedLength, OfficeLegacyImportLimits limits,
        int packedColumnValues = 3, int? packedWidth = null, int spanAdjustment = 0, bool sparseStrings = false,
        int boundaryAdjustment = 0, byte trailerMarker = 0, bool extendedStringAndDate = false,
        bool omitExtendedBoundary = false, int extendedInlineWidth = 512, bool fullStringDirectory = false) {
        var definition = new List<byte>();
        var catalog = new List<byte>();
        int offset = 3;
        int stringBoundary = 0;
        int firstStringEnd = 0;
        for (int ordinal = 0; ordinal < 16; ordinal++) {
            string name = FormattableString.Invariant($"Field{ordinal}");
            bool isString = ordinal == 8 || sparseStrings && ordinal == 6;
            byte type = isString ? (byte)11 : ordinal == 15 ? (byte)2 : (byte)4;
            int width = ordinal == 15 ? 2 : sparseStrings && isString ? (ordinal == 6 ? 6 : 12) : 4;
            byte[] attributes = isString && sparseStrings ? [.. UInt16(width / 2), 0, 0, 0, 1, 0, 0, 0, .. UInt16(width)] : [];
            if (extendedStringAndDate && ordinal == 8) {
                width = extendedInlineWidth;
                attributes = [.. UInt16(255), 0, 0, 0, 1, 0, 0, 0, .. UInt16(10002)];
            }
            if (extendedStringAndDate && ordinal == 9) {
                type = 15;
                width = 8;
            }
            definition.AddRange(Frame(0x73, 0x0700, Frame(0x72, 0x0700, Frame(0x71, 0x0700, Name(name), [type], attributes))));
            byte[] reference = Frame(0x40, 0x0701, Name("Table." + name), [0], UInt16(ordinal), UInt16(ordinal));
            catalog.AddRange(Frame(0x07, 0x0701, Frame(0x41, 0x0701, reference, [0, 0], UInt16(offset))));
            offset += width;
            if (ordinal == (omitExtendedBoundary ? 6 : 8)) stringBoundary = offset;
            if (ordinal == 6) firstStringEnd = offset;
        }

        int compactedBytes = omitExtendedBoundary ? 0 : extendedStringAndDate ? 508 : sparseStrings ? 8 : 0;
        byte[] columnDirectory = packedColumnValues == 3
            ? [.. Int32(stringBoundary + boundaryAdjustment), .. Int32(sparseStrings ? offset - stringBoundary : 0),
                .. Int32(stringBoundary - compactedBytes)]
            : [];
        if (fullStringDirectory) {
            // Every string has a triple; the first string is not compacted.
            columnDirectory = [.. Int32(firstStringEnd), .. Int32(offset - firstStringEnd), .. Int32(firstStringEnd),
                .. Int32(stringBoundary + boundaryAdjustment), .. Int32(offset - stringBoundary),
                .. Int32(stringBoundary - compactedBytes + boundaryAdjustment)];
            packedColumnValues = 6;
        }
        byte[] batch = Frame(0x6d, 0x0800, Int32(2), Int32(packedWidth ?? offset), Int32(0), Int32(compressedLength), UInt16(packedColumnValues),
            columnDirectory, sparseStrings && !fullStringDirectory ? [trailerMarker, 0, 0, 0, 0, 0, 0, 0, 0, 0] : []);
        catalog.AddRange(Frame(0x2d, 0x0701, UInt16(offset), new byte[4], Int32(2), new byte[12], Int32(0),
            new byte[26], Int32(compressedLength + spanAdjustment), new byte[32], UInt16(1), new byte[6], batch));
        return CrystalSavedIndexCatalog.Read(definition.ToArray(), catalog.ToArray(), limits, default);
    }

    private static byte[] Frame(byte tag, ushort schema, params byte[][] pieces) {
        byte[] payload = pieces.SelectMany(piece => piece).ToArray();
        return new byte[] { 0xa0, tag }.Concat(UInt16(schema)).Concat(UInt16(payload.Length)).Concat(payload).ToArray();
    }

    private static byte[] Name(string value) {
        byte[] bytes = Encoding.ASCII.GetBytes(value + "\0");
        return Int32(bytes.Length).Concat(bytes).ToArray();
    }

    private static byte[] UInt16(int value) => [(byte)(value >> 8), (byte)value];

    private static byte[] Int32(int value) => [(byte)(value >> 24), (byte)(value >> 16), (byte)(value >> 8), (byte)value];
}
