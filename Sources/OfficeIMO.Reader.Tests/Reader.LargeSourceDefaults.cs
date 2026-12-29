using System.IO.Compression;
using System.Text;
using OfficeIMO.Reader.Html;
using OfficeIMO.OpenDocument;
using OfficeIMO.Reader.OpenDocument;
using OfficeIMO.Reader.Project;
using OfficeIMO.Reader.Rtf;
using OfficeIMO.Rtf;
using OfficeIMO.Reader.Word;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Reader.Tests;

/// <summary>An ordinary read takes large files; safe ingestion keeps the tight limits of each format.</summary>
public sealed class ReaderLargeSourceDefaultsTests {
    [Fact]
    public void WordPartAboveTenMillionCharacters() {
        using var word = new MemoryStream();
        using (WordDocument document = WordDocument.Create()) {
            string paragraph = new string('x', 1_000_000);
            for (int index = 0; index < 11; index++) document.AddParagraph(paragraph);
            document.AddParagraph("Last paragraph");
            document.Save(word);
        }

        AssertOnlySafeIngestionRefuses(new OfficeDocumentReaderBuilder().AddWordHandler().Build(), word.ToArray(), "book.docx", "Last paragraph");
    }

    [Fact]
    public void ProjectScheduleAboveSixteenMebibytes() {
        var schedule = new StringBuilder("MPX,Fixture,4.0,ANSI\r\n61,90,98,1,40\r\n");
        string filler = new string('x', 1_900);
        for (int task = 1; task <= 9_500; task++) schedule.Append("70,").Append(task).Append(',').Append(task).Append(",Task ").Append(task).Append(' ').Append(filler).Append(",1d\r\n");

        AssertOnlySafeIngestionRefuses(new OfficeDocumentReaderBuilder().AddProjectHandler().Build(),
            Encoding.ASCII.GetBytes(schedule.ToString()), "plan.mpx", "Task 9500 ");
    }

    [Fact]
    public void HtmlAboveOneHundredThousandNodes() {
        string html = string.Concat(Enumerable.Range(1, 51_000).Select(index => "<p>Item " + index + "</p>"));

        AssertOnlySafeIngestionRefuses(new OfficeDocumentReaderBuilder().AddHtmlHandler().Build(),
            Encoding.UTF8.GetBytes(html), "log.html", "Item 51000");
    }

    [Fact]
    public void RtfAboveSixteenMebibytes() {
        string rtf = @"{\rtf1\ansi " + string.Concat(Enumerable.Repeat(new string('x', 1_000_000) + @"\par ", 17)) + @"Last paragraph\par}";

        AssertOnlySafeIngestionRefuses(new OfficeDocumentReaderBuilder().AddRtfHandler().Build(),
            Encoding.ASCII.GetBytes(rtf), "book.rtf", "Last paragraph");
    }

    [Fact]
    public void ReadingTheRtfLoadOptionsKeepsTheSafeLimits() {
        byte[] rtf = Encoding.ASCII.GetBytes(@"{\rtf1\ansi " + string.Concat(Enumerable.Repeat(new string('x', 1_000_000) + @"\par ", 9)) + "}");
        var options = new ReaderRtfOptions();
        options.LoadOptions!.HyperlinkPolicy = RtfHyperlinkReadPolicy.AllowAll;
        var raised = new ReaderRtfOptions { LoadOptions = new RtfLoadOptions() };
        var assigned = new ReaderRtfOptions();
        assigned.LoadOptions!.Limits.MaxTextCharacters = new RtfReadLimits().MaxTextCharacters;

        Assert.Equal("MaxTextCharacters", Assert.Throws<OfficeLimitExceededException>(() => Read(options)).LimitName);
        Assert.NotEmpty(Read(raised));
        Assert.NotEmpty(Read(assigned));

        IReadOnlyList<ReaderChunk> Read(ReaderRtfOptions format) => new OfficeDocumentReaderBuilder().AddRtfHandler(format).Build()
            .ReadDocument(new MemoryStream(rtf), "book.rtf", ReaderOptions.CreateSafeIngestion()).Chunks;
    }

    [Fact]
    public void AnExplicitOpenDocumentLimitAppliesToSafeIngestionEvenWhenItEqualsTheDefault() {
        OdtDocument document = OdtDocument.Create();
        // Varied letters keep the compression ratio of an ordinary document.
        var random = new Random(1);
        document.AddParagraph(new string(Enumerable.Range(0, 11_000_000).Select(_ => (char)('a' + random.Next(26))).ToArray()));
        using var flat = new MemoryStream();
        document.Save(flat, new OdfSaveOptions { Format = OdfFileFormat.FlatXml });
        var unset = new ReaderOpenDocumentOptions();
        var explicitLimit = new ReaderOpenDocumentOptions { MaxXmlCharacters = unset.MaxXmlCharacters };

        Assert.Contains("MaxXmlCharacters", Assert.Throws<OfficeLimitExceededException>(() => Read(unset)).LimitName);
        Assert.NotEmpty(Read(explicitLimit));

        IReadOnlyList<ReaderChunk> Read(ReaderOpenDocumentOptions format) => new OfficeDocumentReaderBuilder().AddOpenDocumentHandler(format).Build()
            .ReadDocument(new MemoryStream(flat.ToArray()), "book.fodt", ReaderOptions.CreateSafeIngestion()).Chunks;
    }

    private static void AssertOnlySafeIngestionRefuses(OfficeDocumentReader reader, byte[] source, string name, string lastText) {
        IReadOnlyList<ReaderChunk> chunks = reader.ReadDocument(new MemoryStream(source), name).Chunks;

        Assert.Contains(chunks, chunk => chunk.Text.Contains(lastText, StringComparison.Ordinal));
        Exception failure = Assert.ThrowsAny<Exception>(() => reader.ReadDocument(new MemoryStream(source), name, ReaderOptions.CreateSafeIngestion()));
        Assert.True(failure is OfficeLimitExceededException or System.Xml.XmlException, failure.ToString());
    }
}
