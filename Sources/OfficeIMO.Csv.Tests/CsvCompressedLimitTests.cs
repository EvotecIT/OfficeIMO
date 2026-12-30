using System.IO.Compression;
using System.Text;
using OfficeIMO.Core;
using Xunit;

namespace OfficeIMO.Csv.Tests;

public class CsvCompressedLimitTests
{
    [Fact]
    public void StreamedCompressedCsvGoesPastTheDefaultLimitForOrdinaryDataOnly()
    {
        var random = new Random(1);
        var ordinary = new StringBuilder();
        while (ordinary.Length < 1_000_000)
            ordinary.Append(random.Next()).Append(",Warsaw,delivered on time and paid in full,").Append(random.Next(100)).Append('\n');

        // One megabyte is written 270 times, which is just above the default limit of 256 MiB.
        Assert.Equal(ordinary.ToString().Count(c => c == '\n') * 270L, CountRows(Compress(ordinary.ToString(), CompressionLevel.Fastest)));

        string repeated = string.Concat(Enumerable.Repeat(new string('a', 999) + "\n", 1_000));
        var failure = Assert.Throws<OfficeLimitExceededException>(() => CountRows(Compress(repeated, CompressionLevel.Optimal)));
        Assert.Equal(nameof(CsvLoadOptions.MaxDecompressedBytes), failure.LimitName);
    }

    private static byte[] Compress(string block, CompressionLevel level)
    {
        byte[] bytes = Encoding.ASCII.GetBytes(block);
        using var output = new MemoryStream();
        using (var gzip = new GZipStream(output, level, leaveOpen: true))
            for (int index = 0; index < 270; index++) gzip.Write(bytes, 0, bytes.Length);
        return output.ToArray();
    }

    private static long CountRows(byte[] source)
    {
        using CsvDataReader reader = CsvDocument.OpenReader(new MemoryStream(source),
            new CsvLoadOptions { CompressionType = CsvCompressionType.GZip, HasHeaderRow = false });
        long rows = 0;
        while (reader.Read()) rows++;
        return rows;
    }
}
