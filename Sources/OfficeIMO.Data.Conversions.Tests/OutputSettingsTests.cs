using OfficeIMO.Csv;
using OfficeIMO.Data.Conversions;
using Xunit;

namespace OfficeIMO.Data.Conversions.Tests;

// File conflict, output limit and loss policy of a data conversion, and the CSV writer settings they replace.
public sealed class OutputSettingsTests : IDisposable {
    private readonly string _directory = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "officeimo-data-output-" + Guid.NewGuid().ToString("N"))).FullName;

    public void Dispose() => Directory.Delete(_directory, recursive: true);

    [Fact]
    public void FileConflict_DecidesWhatHappensToAnExistingTarget() {
        string input = Write("in.json", "[{\"a\":1}]"), output = Write("out.csv", "existing");

        Assert.Throws<IOException>(() => DataConversion.Convert(input, output, new DataConversionOptions { FileConflict = OfficeFileConflictPolicy.Fail }));
        OfficeConversionReport renamed = DataConversion.Convert(input, output, new DataConversionOptions { FileConflict = OfficeFileConflictPolicy.Rename });

        Assert.Equal("existing", File.ReadAllText(output));
        Assert.Equal(Path.Combine(_directory, "out-2.csv"), renamed.OutputPath);
        Assert.Equal("a\r\n1\r\n", File.ReadAllText(renamed.OutputPath!));
        DataConversion.Convert(input, output);
        Assert.Equal("a\r\n1\r\n", File.ReadAllText(output));
        Assert.Equal(3, Directory.GetFiles(_directory).Length);
    }

    [Theory]
    [InlineData("out.yaml")]
    [InlineData("out.csv")]
    [InlineData("out.tsv")]
    [InlineData("out.xml")]
    public void OutputLimit_LeavesTheTargetUnchanged(string name) {
        string input = Write("in.json", "[" + string.Join(",", Enumerable.Repeat("{\"a\":\"0123456789\"}", 200)) + "]");
        string output = Write(name, "existing");
        // The nested writer settings allow more; the conversion's own limit applies.
        var options = new DataConversionOptions { MaxOutputBytes = 500, CsvWriter = name == "out.csv" ? new CsvSaveOptions { MaxOutputBytes = 1_000_000 } : null };

        Assert.Equal("MaxOutputBytes", Assert.Throws<OfficeLimitExceededException>(() => DataConversion.Convert(input, output, options)).LimitName);

        Assert.Equal("existing", File.ReadAllText(output));
        Assert.Equal(2, Directory.GetFiles(_directory).Length);
    }

    [Theory]
    [InlineData(DataFormat.Csv, "a\r\n1\r\n")]
    [InlineData(DataFormat.Yaml, "- a: 1\n")]
    public void StreamOutput_ReplacesTheOldContentOnlyWhenTheConversionSucceeds(DataFormat target, string expected) {
        using var output = new MemoryStream();
        output.Write(new byte[500], 0, 500);
        byte[] before = output.ToArray();

        Assert.Throws<OfficeLimitExceededException>(() => Convert(new DataConversionOptions { MaxOutputBytes = 2 }));
        Assert.Equal(before, output.ToArray());

        Convert(null);
        Assert.Equal(expected, System.Text.Encoding.UTF8.GetString(output.ToArray()));
        Assert.Equal(0, output.Position);

        void Convert(DataConversionOptions? options) {
            using var input = new MemoryStream(System.Text.Encoding.UTF8.GetBytes("[{\"a\":1}]"));
            DataConversion.Convert(input, DataFormat.Json, output, target, options);
        }
    }

    [Theory]
    [InlineData("café", "caf?", true)]
    [InlineData("cafe", "cafe", false)]
    public void JsonRowsReportOnlyCharactersLostToTheDestinationEncoding(string value, string expected, bool loss) {
        string input = Write("in.json", "[{\"label\":\"" + value + "\"}]");
        string output = Path.Combine(_directory, "out.csv");
        var options = new DataConversionOptions {
            LossPolicy = OfficeLossPolicy.Report,
            CsvWriter = new CsvSaveOptions { Encoding = System.Text.Encoding.ASCII }
        };

        OfficeConversionReport report = DataConversion.Convert(input, output, options);

        Assert.Equal("label\r\n" + expected + "\r\n", File.ReadAllText(output));
        Assert.Equal(loss, report.Diagnostics.Any(item => item.Code == OfficeDiagnosticCodes.ContentOmitted));
    }

    [Fact]
    public void InvalidSettings_AreRejectedBeforeTheTargetIsTouched() {
        string input = Write("in.json", "[{\"a\":1}]"), output = Path.Combine(_directory, "out.csv");

        Assert.Throws<ArgumentOutOfRangeException>(() => DataConversion.Convert(input, output, new DataConversionOptions { MaxColumns = 0 }));
        Assert.Throws<ArgumentException>(() => DataConversion.Convert(input, output, new DataConversionOptions { RootName = " " }));

        Assert.False(File.Exists(output));
    }

    private string Write(string name, string text) {
        string path = Path.Combine(_directory, name);
        File.WriteAllText(path, text);
        return path;
    }
}
