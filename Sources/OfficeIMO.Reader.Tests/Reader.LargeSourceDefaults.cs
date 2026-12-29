using System.IO.Compression;
using System.Text;
using OfficeIMO.Reader.Html;
using OfficeIMO.Reader.Project;
using OfficeIMO.Reader.Rtf;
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

    private static void AssertOnlySafeIngestionRefuses(OfficeDocumentReader reader, byte[] source, string name, string lastText) {
        IReadOnlyList<ReaderChunk> chunks = reader.ReadDocument(new MemoryStream(source), name).Chunks;

        Assert.Contains(chunks, chunk => chunk.Text.Contains(lastText, StringComparison.Ordinal));
        Exception failure = Assert.ThrowsAny<Exception>(() => reader.ReadDocument(new MemoryStream(source), name, ReaderOptions.CreateSafeIngestion()));
        Assert.True(failure is OfficeLimitExceededException or System.Xml.XmlException, failure.ToString());
    }
}
