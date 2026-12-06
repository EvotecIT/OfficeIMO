using OfficeIMO.Data.Parquet;

namespace OfficeIMO.Tests;

public sealed class ApacheCorpusTests {
    [Theory]
    [InlineData("byte_stream_split.zstd.parquet")]
    [InlineData("byte_stream_split_extended.gzip.parquet")]
    [InlineData("datapage_v2.snappy.parquet")]
    [InlineData("datapage_v2_empty_datapage.snappy.parquet")]
    [InlineData("empty_data_pages_v2.parquet")]
    [InlineData("page_v2_empty_compressed.parquet")]
    [InlineData("delta_length_byte_array.parquet")]
    [InlineData("lz4_raw_compressed.parquet")]
    [InlineData("nested_lists.snappy.parquet")]
    [InlineData("nested_maps.snappy.parquet")]
    [InlineData("nested_structs.rust.parquet")]
    [InlineData("plain-dict-uncompressed-checksum.parquet")]
    public void AdmitsIndependentPagesAndReconstructsTheDeclaredRows(string name) {
        using var reader = ParquetDocument.Open(Fixture(name), new ParquetReadOptions { TemporalAsInteger = true });
        long count = 0;
        while (reader.Read()) count++;
        Assert.Equal(reader.FileRowCount, count);
    }

    [Fact]
    public void ReadsDeltaEncodedValuesMatchingTheIndependentCsv() {
        var headers = new[] { "c_customer_sk", "c_first_name", "c_last_name" };
        using var reader = ParquetDocument.Open(Fixture("delta_encoding_optional_column.parquet"),
            new ParquetReadOptions { Columns = headers });
        using var expected = OfficeIMO.Csv.CsvDocument.OpenReader(Fixture("delta_encoding_optional_column_expect.csv"));
        while (expected.Read()) {
            Assert.True(reader.Read());
            for (int i = 0; i < headers.Length; i++) {
                string? expectedText = Convert.ToString(expected[headers[i]], System.Globalization.CultureInfo.InvariantCulture);
                string? actualText = Convert.ToString(reader.GetValue(i), System.Globalization.CultureInfo.InvariantCulture);
                Assert.Equal(expectedText, actualText);
            }
        }
        Assert.False(reader.Read());
    }

    [Fact]
    public void RejectsIndependentFixtureWithACorruptPageChecksum() {
        using var reader = ParquetDocument.Open(Fixture("rle-dict-uncompressed-corrupt-checksum.parquet"));
        Assert.Throws<InvalidDataException>(() => { while (reader.Read()) { } });
    }

    private static string Fixture(string name) => Path.Combine(AppContext.BaseDirectory, "Fixtures", "Apache", name);
}
