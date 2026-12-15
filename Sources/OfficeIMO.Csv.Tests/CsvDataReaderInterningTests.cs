using System.Text;
using Xunit;

namespace OfficeIMO.Csv.Tests;

public sealed class CsvDataReaderInterningTests
{
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ReaderSharesNormalizedFieldsAcrossQuotedFallbackWithinOneRead(bool trim)
    {
        const string csv = "Name,Other\nshared-value,Name\n\"shared-value\",\"Łódź\"\nshared-value,Łódź\n";
        var options = new CsvLoadOptions {
            DetectDelimiter = false, InternStrings = true, TrimWhitespace = trim
        };
        string retained;
        using (var input = new MemoryStream(Encoding.UTF8.GetBytes(csv)))
        using (var reader = CsvDocument.OpenReader(input, options))
        {
            Assert.True(reader.Read());
            retained = reader.GetString(0);
            Assert.Equal("shared-value", retained);
            Assert.Same(reader.GetName(0), reader.GetValue(1));
            Assert.True(reader.Read());
            Assert.Same(retained, reader.GetValue(0));
            string unicode = reader.GetString(1);
            Assert.Equal("Łódź", unicode);
            var values = new object[2];
            Assert.Equal(2, reader.GetValues(values));
            Assert.Same(retained, values[0]);
            Assert.Same(unicode, values[1]);
            Assert.True(reader.Read());
            Assert.Same(retained, reader.GetString(0));
            Assert.Same(unicode, reader.GetValue(1));
            Assert.False(reader.Read());
        }
        using (var input = new MemoryStream(Encoding.UTF8.GetBytes(csv)))
        using (var reader = CsvDocument.OpenReader(input, options))
        {
            Assert.True(reader.Read());
            Assert.Equal(retained, reader.GetString(0));
            Assert.NotSame(retained, reader.GetString(0));
        }
        Assert.Equal("shared-value", retained);
    }

    [Fact]
    public void OverlappingInternedReadersKeepExclusiveCachesAcrossFallbackAndDisposal()
    {
        const string csv = "Value,Other\nshared-value-123,shared-value-123\n\"shared-value-123\",tail\nshared-value-123,tail\n";
        byte[] bytes = Encoding.UTF8.GetBytes(csv);
        var options = new CsvLoadOptions { DetectDelimiter = false, InternStrings = true };

        using (var warmup = CsvDocument.OpenReader(new MemoryStream(bytes), options))
            while (warmup.Read()) _ = warmup.GetString(0);

        using var first = CsvDocument.OpenReader(new MemoryStream(bytes), options);
        Assert.True(first.Read());
        string retained = first.GetString(0);
        Assert.Equal("shared-value-123", retained);
        Assert.Same(retained, first.GetString(1));

        using (var second = CsvDocument.OpenReader(new MemoryStream(bytes), options))
        {
            Assert.True(second.Read());
            Assert.Equal(retained, second.GetString(0));
            Assert.NotSame(retained, second.GetString(0));
        }

        Assert.True(first.Read());
        Assert.Same(retained, first.GetString(0));
        string tail = first.GetString(1);
        Assert.Equal("tail", tail);
        Assert.True(first.Read());
        Assert.Same(retained, first.GetString(0));
        Assert.Same(tail, first.GetString(1));
        Assert.False(first.Read());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void InternedReaderPreservesProgressFailureAndCancellationOrdering(bool cancel)
    {
        using var cancellation = new System.Threading.CancellationTokenSource();
        var failure = new InvalidOperationException("progress failed");
        using var input = new MemoryStream(Encoding.UTF8.GetBytes("V\none\ntwo\n"));
        using var reader = CsvDocument.OpenReader(input, new CsvLoadOptions {
            DetectDelimiter = false,
            InternStrings = true,
            ProgressReportInterval = cancel ? 2 : 1,
            Progress = new SyncProgress<CsvProgress>(_ => { if (cancel) cancellation.Cancel(); else throw failure; })
        }, cancellation.Token);
        if (cancel)
        {
            Assert.True(reader.Read());
            Assert.Equal("one", reader.GetString(0));
            Assert.ThrowsAny<OperationCanceledException>(() => reader.Read());
        }
        else
        {
            Assert.Same(failure, Assert.Throws<InvalidOperationException>(() => reader.Read()));
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ReaderSkipsRecordsEmptiedByItsDecoder(bool intern)
    {
        var encoding = (Encoding)new UTF8Encoding(false).Clone();
        encoding.DecoderFallback = new DecoderReplacementFallback("");
        byte[] csv = { (byte)'V', 10, 0xFF, 10, (byte)'k', (byte)'e', (byte)'p', (byte)'t', 10 };
        using var input = new MemoryStream(csv);
        using var reader = CsvDocument.OpenReader(input, new CsvLoadOptions {
            Encoding = encoding, DetectDelimiter = false, InternStrings = intern
        });
        Assert.True(reader.Read());
        Assert.Equal("kept", reader.GetString(0));
        Assert.False(reader.Read());
    }

    [Fact]
    public void ReaderKeepsSharingRepeatedValuesBesideColumnsOfUniqueValues()
    {
        var csv = new StringBuilder("Id,Status,Notes\n");
        for (int row = 0; row < 5000; row++) csv.Append(row).Append(',').Append(row % 3 == 0 ? "open" : "closed").Append(",note ").Append(row).Append('\n');
        using var reader = CsvDocument.OpenReader(new MemoryStream(Encoding.UTF8.GetBytes(csv.ToString())),
            new CsvLoadOptions { DetectDelimiter = false, InternStrings = true });
        string? open = null, closed = null;
        int rows = 0;
        while (reader.Read())
        {
            Assert.Equal(rows.ToString(System.Globalization.CultureInfo.InvariantCulture), reader.GetString(0));
            Assert.Equal("note " + rows, reader.GetString(2));
            string status = reader.GetString(1);
            if (rows % 3 == 0) Assert.Same(open ??= status, status);
            else Assert.Same(closed ??= status, status);
            rows++;
        }
        Assert.Equal(5000, rows);
        Assert.Equal("open", open);
        Assert.Equal("closed", closed);
    }
}
