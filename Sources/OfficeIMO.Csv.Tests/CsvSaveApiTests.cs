using System.IO.Compression;
using System.Text;
using OfficeIMO.Csv;
using Xunit;

namespace OfficeIMO.Csv.Tests;

public class CsvSaveApiTests
{
    [Fact]
    public void WriterOptionsFromSaveOptions_WriteTheSameTextAndStayIndependent()
    {
        var save = new CsvSaveOptions { Delimiter = ';', NewLine = "\n", QuoteMode = CsvQuoteMode.Always, NullValue = "NULL" };
        var options = new CsvWriterOptions(save) { LeaveOpen = true };
        save.Delimiter = '|';

        using var output = new StringWriter();
        using (var writer = CsvDocument.CreateWriter(output, options))
        {
            writer.WriteObject(new Dictionary<string, object?> { ["Name"] = "Ada", ["Value"] = null });
        }

        Assert.Equal("\"Name\";\"Value\"\n\"Ada\";\"NULL\"\n", output.ToString());
        output.Write("open");
    }

    [Theory]
    [InlineData(CsvCompressionType.None, false)]
    [InlineData(CsvCompressionType.GZip, false)]
    [InlineData(CsvCompressionType.None, true)]
    public void RowWriter_KeepsTheExistingFileWhenTheTextCannotBeEncoded(CsvCompressionType compression, bool utf16)
    {
        string directory = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "OfficeIMO.Csv.Encoding." + Guid.NewGuid().ToString("N"))).FullName;
        string path = Path.Combine(directory, "rows.csv");
        try
        {
            File.WriteAllText(path, "earlier export");
            Encoding strict = utf16 ? new UnicodeEncoding(false, false, true) : new UTF8Encoding(false, true);
            var options = new CsvSaveOptions { Encoding = strict, CompressionType = compression };
            Assert.ThrowsAny<EncoderFallbackException>(() => CsvDocument.SaveObjects(path, new[] { new { Name = "\ud800" } }, options));

            Assert.Equal("earlier export", File.ReadAllText(path));
            Assert.Equal(path, Assert.Single(Directory.GetFiles(directory)));

            options.Encoding = utf16 ? new UnicodeEncoding(false, false) : new UTF8Encoding(false);
            CsvDocument.SaveObjects(path, new[] { new { Name = "Ada" } }, options);
            Assert.NotEqual("earlier export", File.ReadAllText(path));
        }
        finally
        {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public async Task Writes_RefuseTextTheEncodingCannotRepresentUnlessLossIsReported()
    {
        string path = Path.Combine(Path.GetTempPath(), "OfficeIMO.Csv.Loss." + Guid.NewGuid().ToString("N") + ".csv");
        var rows = new[] { new { Name = "Zo\u00eb" } };
        var options = new CsvSaveOptions { Encoding = Encoding.ASCII, NewLine = "\n" };
        CsvDocument document = CsvDocument.Parse("Name\nZo\u00eb\n");
        try
        {
            File.WriteAllText(path, "Name\n");
            Assert.ThrowsAny<EncoderFallbackException>(() => document.ToBytes(options));
            Assert.ThrowsAny<EncoderFallbackException>(() => document.Save(path, options));
            await Assert.ThrowsAnyAsync<EncoderFallbackException>(() => document.SaveAsync(path, options));
            Assert.Equal("Name\n", File.ReadAllText(path));

            options.LossPolicy = OfficeLossPolicy.Report;
            CsvDocument.SaveObjects(path, rows, options);
            Assert.EndsWith("Zo?\n", File.ReadAllText(path));
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AFailedWriteIsNotPublishedWhenTheWriterCanStillClose(bool utf16)
    {
        string path = Path.Combine(Path.GetTempPath(), "OfficeIMO.Csv.Failed." + Guid.NewGuid().ToString("N") + ".csv");
        try
        {
            File.WriteAllText(path, "earlier export");
            var options = new CsvSaveOptions { Encoding = utf16 ? new UnicodeEncoding(false, false) : null };
            TextWriter writer = CsvFile.CreateTextWriter(path, options, bufferSize: 256);
            Assert.ThrowsAny<EncoderFallbackException>(() => writer.Write(new string('a', 300) + "\ud800" + new string('b', 8000)));
            try { writer.Dispose(); } catch (EncoderFallbackException) { }
            Assert.Equal("earlier export", File.ReadAllText(path));
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RowWriter_IsNotPublishedAfterARowItsEncodingRefuses(bool dataReader)
    {
        string path = Path.Combine(Path.GetTempPath(), "OfficeIMO.Csv.Refused." + Guid.NewGuid().ToString("N") + ".csv");
        try
        {
            File.WriteAllText(path, "earlier export");
            // .NET Framework buffers the row, so there the encoding refuses it when the writer closes.
            Assert.ThrowsAny<EncoderFallbackException>(() =>
            {
                using CsvRowWriter writer = CsvDocument.CreateWriter(path);
                if (dataReader)
                {
                    var table = new System.Data.DataTable();
                    table.Columns.Add("Name", typeof(string));
                    table.Rows.Add("Ada");
                    table.Rows.Add("\ud800");
                    using System.Data.DataTableReader reader = table.CreateDataReader();
                    writer.WriteDataReader(reader);
                }
                else
                {
                    writer.WriteObject(new { Name = "Ada" });
                    writer.WriteObject(new { Name = "\ud800" });
                }
            });
            Assert.Equal("earlier export", File.ReadAllText(path));
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void ToString_AppliesMaxOutputBytes()
    {
        CsvDocument document = CsvDocument.Parse("Name\nZo\u00eb\n");
        var options = new CsvSaveOptions { NewLine = "\n", Encoding = new UTF8Encoding(false), MaxOutputBytes = 10 };
        Assert.Equal("Name\nZo\u00eb\n", document.ToCsv(options));
        options.MaxOutputBytes = 9;
        Assert.Equal("MaxOutputBytes", Assert.Throws<OfficeLimitExceededException>(() => document.ToCsv(options)).LimitName);

        // A fallback that writes several characters for one counts in full.
        options.Encoding = Encoding.GetEncoding("us-ascii", new EncoderReplacementFallback("[unknown]"), DecoderFallback.ReplacementFallback);
        options.LossPolicy = OfficeLossPolicy.Report;
        options.MaxOutputBytes = 16;
        Assert.Equal("MaxOutputBytes", Assert.Throws<OfficeLimitExceededException>(() => document.ToCsv(options)).LimitName);
        options.MaxOutputBytes = 17;
        Assert.Equal("Name\nZo\u00eb\n", document.ToCsv(options));
    }

    [Fact]
    public void Append_KeepsTheConversionsOfACustomEncoding()
    {
        string path = Path.Combine(Path.GetTempPath(), "OfficeIMO.Csv.Custom." + Guid.NewGuid().ToString("N") + ".csv");
        try
        {
            File.WriteAllText(path, "name\n");
            CsvDocument.SaveObjects(path, new[] { new { Name = "ada" } },
                new CsvSaveOptions { Encoding = new UpperCaseEncoding(), Append = true, IncludeHeaderRow = false, NewLine = "\n" });
            Assert.Equal("name\nADA\n", File.ReadAllText(path));
        }
        finally
        {
            File.Delete(path);
        }
    }

    private sealed class UpperCaseEncoding : UTF8Encoding
    {
        internal UpperCaseEncoding() : base(true) { }
        public override Encoder GetEncoder() => new UpperCaseEncoder(new UTF8Encoding(false).GetEncoder());

        private sealed class UpperCaseEncoder : Encoder
        {
            private readonly Encoder _inner;
            internal UpperCaseEncoder(Encoder inner) => _inner = inner;
            private static char[] Convert(char[] chars, int index, int count) => new string(chars, index, count).ToUpperInvariant().ToCharArray();
            public override int GetByteCount(char[] chars, int index, int count, bool flush) => _inner.GetByteCount(Convert(chars, index, count), 0, count, flush);
            public override int GetBytes(char[] chars, int charIndex, int charCount, byte[] bytes, int byteIndex, bool flush) =>
                _inner.GetBytes(Convert(chars, charIndex, charCount), 0, charCount, bytes, byteIndex, flush);
        }
    }

    [Fact]
    public void Save_Stream_And_ToBytes_Produce_Equivalent_Output()
    {
        var document = CreateDocument();
        var options = new CsvSaveOptions { NewLine = "\n" };
        byte[] expected = document.ToBytes(options);

        using var stream = new MemoryStream();
        document.Save(stream, options);
        using MemoryStream encoded = new System.IO.MemoryStream(document.ToBytes(options));

        Assert.Equal(expected, stream.ToArray());
        Assert.Equal(expected, encoded.ToArray());
        Assert.Equal(0, encoded.Position);
        Assert.Equal("Name,Value\nAlpha,1\n", Encoding.UTF8.GetString(expected));
    }

    [Theory]
    [InlineData(CsvCompressionType.None)]
    [InlineData(CsvCompressionType.GZip)]
    public void RowWriter_KeepsTheExistingFileWhenTheLimitStopsTheOutput(CsvCompressionType compression)
    {
        string directory = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "OfficeIMO.Csv.Limit." + Guid.NewGuid().ToString("N"))).FullName;
        string path = Path.Combine(directory, "rows.csv");
        try
        {
            File.WriteAllText(path, "earlier export");
            var options = new CsvWriterOptions { MaxOutputBytes = 16, CompressionType = compression };
            Assert.Equal("MaxOutputBytes", Assert.Throws<OfficeLimitExceededException>(() =>
            {
                using var writer = CsvDocument.CreateWriter(path, options);
                writer.WriteObject(new Dictionary<string, object?> { ["Name"] = Guid.NewGuid().ToString(), ["Value"] = Guid.NewGuid().ToString() });
            }).LimitName);

            Assert.Equal("earlier export", File.ReadAllText(path));
            Assert.Equal(new[] { path }, Directory.GetFiles(directory));
        }
        finally
        {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public void RowWriters_ReportRowsAndReplacedCharacters()
    {
        using var table = new System.Data.DataTable();
        table.Columns.Add("Name", typeof(string));
        table.Rows.Add("Za\u017c\u00f3\u0142\u0107");
        table.Rows.Add("Plain");
        var options = new CsvSaveOptions { Encoding = Encoding.ASCII, LossPolicy = OfficeLossPolicy.Report };
        using var stream = new MemoryStream();
        using System.Data.IDataReader reader = table.CreateDataReader();

        OfficeConversionReport report = CsvDocument.WriteDataReader(stream, reader, options);

        Assert.Equal(2, report.ItemsWritten);
        Assert.True(report.HasLoss);
        Assert.False(CsvDocument.WriteDataTable(new MemoryStream(), table).HasLoss);
        // A TextWriter has no file or byte count these settings could act on.
        Assert.Throws<ArgumentException>(() => CsvDocument.WriteDataTable(new StringWriter(), table, new CsvSaveOptions { MaxOutputBytes = 10 }));
        // Assigning the default value is still an assignment the text writer cannot honour.
        Assert.Throws<ArgumentException>(() => CsvDocument.WriteDataTable(new StringWriter(), table,
            new CsvSaveOptions { MaxOutputBytes = OfficeOutputOptions.DefaultMaxOutputBytes }));
    }

    [Fact]
    public async Task SaveAsync_Path_Infers_GZip_Compression()
    {
        string path = Path.Combine(Path.GetTempPath(), "OfficeIMO.Csv.Async." + Guid.NewGuid().ToString("N") + ".csv.gz");
        try
        {
            await CreateDocument().SaveAsync(path, new CsvSaveOptions { NewLine = "\n" });

            using var file = File.OpenRead(path);
            using var gzip = new GZipStream(file, CompressionMode.Decompress);
            using var reader = new StreamReader(gzip, Encoding.UTF8);
            Assert.Equal("Name,Value\nAlpha,1\n", await reader.ReadToEndAsync());
        }
        finally
        {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Fact]
    public async Task SaveAsync_Append_Honors_Path_Policy_Without_Leaking_It_Into_Serialization()
    {
        string path = Path.Combine(Path.GetTempPath(), "OfficeIMO.Csv.AsyncAppend." + Guid.NewGuid().ToString("N") + ".csv");
        try
        {
            File.WriteAllText(path, "Name,Value\nAlpha,1\n");
            await CsvDocument.Create()
                .Headers("Name", "Value")
                .AddRow("Beta", 2)
                .SaveAsync(path, new CsvSaveOptions { Append = true, IncludeHeaderRow = false, NewLine = "\n" });

            Assert.Equal("Name,Value\nAlpha,1\nBeta,2\n", File.ReadAllText(path));
        }
        finally
        {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task SaveAsync_Append_Does_Not_Write_Encoding_Preamble_Into_Existing_Content(bool useUtf16)
    {
        string path = Path.Combine(Path.GetTempPath(), "OfficeIMO.Csv.AsyncAppendBom." + Guid.NewGuid().ToString("N") + ".csv");
        Encoding encoding = useUtf16 ? Encoding.Unicode : new UTF8Encoding(encoderShouldEmitUTF8Identifier: true);
        try
        {
            File.WriteAllText(path, "Name,Value\nAlpha,1\n", encoding);
            await CsvDocument.Create()
                .Headers("Name", "Value")
                .AddRow("Beta", 2)
                .SaveAsync(path, new CsvSaveOptions {
                    Append = true,
                    IncludeHeaderRow = false,
                    NewLine = "\n",
                    Encoding = encoding
                });

            byte[] bytes = File.ReadAllBytes(path);
            byte[] preamble = encoding.GetPreamble();
            Assert.True(bytes.Take(preamble.Length).SequenceEqual(preamble));
            Assert.Equal(-1, FindSequence(bytes, preamble, preamble.Length));
            Assert.Equal("Name,Value\nAlpha,1\nBeta,2\n", File.ReadAllText(path, encoding));
        }
        finally
        {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Fact]
    public void Save_Path_Creates_Missing_Parent_Directory()
    {
        string directory = CreateMissingDirectoryPath();
        string path = Path.Combine(directory, "document.csv");
        try
        {
            CreateDocument().Save(path, new CsvSaveOptions { NewLine = "\n" });

            Assert.Equal("Name,Value\nAlpha,1\n", File.ReadAllText(path));
        }
        finally
        {
            DeleteDirectoryIfExists(directory);
        }
    }

    [Fact]
    public void Save_Append_Creates_Missing_Parent_Directory()
    {
        string directory = CreateMissingDirectoryPath();
        string path = Path.Combine(directory, "document.csv");
        try
        {
            CreateDocument().Save(path, new CsvSaveOptions { Append = true, NewLine = "\n" });

            Assert.Equal("Name,Value\nAlpha,1\n", File.ReadAllText(path));
        }
        finally
        {
            DeleteDirectoryIfExists(directory);
        }
    }

    [Fact]
    public void RenameConflictPolicyIsRejectedBeforeTheFileIsTouched()
    {
        string path = Path.Combine(Path.GetTempPath(), "OfficeIMO.Csv.Rename." + Guid.NewGuid().ToString("N") + ".csv");
        try
        {
            File.WriteAllText(path, "existing");
            var document = CsvDocument.Parse("a,b\n1,2");

            Assert.Throws<ArgumentException>(() => document.Save(path, new CsvSaveOptions { FileConflict = OfficeFileConflictPolicy.Rename }));
            Assert.Throws<ArgumentException>(() => new CsvSaveOptions { EscapeMode = CsvEscapeMode.Backslash }.Validate());

            Assert.Equal("existing", File.ReadAllText(path));
        }
        finally
        {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Fact]
    public void CreateTextWriter_NoClobberClaimsDestinationAtomically()
    {
        string path = Path.Combine(Path.GetTempPath(), "OfficeIMO.Csv.NoClobber." + Guid.NewGuid().ToString("N") + ".csv");
        try
        {
            File.WriteAllText(path, "existing");

            Assert.Throws<IOException>(() =>
                CsvFile.CreateTextWriter(path, new CsvSaveOptions { FileConflict = OfficeFileConflictPolicy.Fail }));

            Assert.Equal("existing", File.ReadAllText(path));
        }
        finally
        {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Fact]
    public async Task SaveAsync_Append_Creates_Missing_Parent_Directory()
    {
        string directory = CreateMissingDirectoryPath();
        string path = Path.Combine(directory, "document.csv");
        try
        {
            await CreateDocument().SaveAsync(path, new CsvSaveOptions { Append = true, NewLine = "\n" });

            Assert.Equal("Name,Value\nAlpha,1\n", File.ReadAllText(path));
        }
        finally
        {
            DeleteDirectoryIfExists(directory);
        }
    }

    [Fact]
    public async Task SaveAsync_Rejects_Compressed_Append_Inferred_From_Path()
    {
        string path = Path.Combine(Path.GetTempPath(), "OfficeIMO.Csv.AsyncAppend." + Guid.NewGuid().ToString("N") + ".csv.gz");
        await Assert.ThrowsAsync<NotSupportedException>(() =>
            CreateDocument().SaveAsync(path, new CsvSaveOptions { Append = true }));
        Assert.False(File.Exists(path));
    }

    [Fact]
    public async Task SaveAsync_PreCanceled_Path_Does_Not_Create_File()
    {
        string path = Path.Combine(Path.GetTempPath(), "OfficeIMO.Csv.Canceled." + Guid.NewGuid().ToString("N") + ".csv");
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            CreateDocument().SaveAsync(path, cancellationToken: new CancellationToken(canceled: true)));
        Assert.False(File.Exists(path));
    }

    private static CsvDocument CreateDocument() => CsvDocument.Create()
        .Headers("Name", "Value")
        .AddRow("Alpha", 1);

    private static int FindSequence(byte[] bytes, byte[] sequence, int startIndex)
    {
        for (int index = startIndex; index <= bytes.Length - sequence.Length; index++)
        {
            bool matches = true;
            for (int offset = 0; offset < sequence.Length; offset++)
            {
                if (bytes[index + offset] == sequence[offset]) continue;
                matches = false;
                break;
            }

            if (matches) return index;
        }

        return -1;
    }

    private static string CreateMissingDirectoryPath() =>
        Path.Combine(Path.GetTempPath(), "OfficeIMO.Csv.Save." + Guid.NewGuid().ToString("N"));

    private static void DeleteDirectoryIfExists(string path)
    {
        if (Directory.Exists(path)) Directory.Delete(path, recursive: true);
    }
}
