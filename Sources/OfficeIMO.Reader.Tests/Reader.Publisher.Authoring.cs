using OfficeIMO.Drawing;
using OfficeIMO.Publisher;
using OfficeIMO.Reader.Publisher;
using OfficeIMO.Tests;
using Xunit;

namespace OfficeIMO.Reader.Tests;

public sealed class ReaderPublisherAuthoringTests {
    [Fact]
    public void SourceFreePublicationProjectsCompleteStoriesAndCurrentTablesWithoutNativeRecoveryClaims() {
        PublisherDocument document = PublisherDocument.Create(new PublisherCreateOptions { Width = OfficeLength.Points(792), Height = OfficeLength.Points(612) });
        PublisherPage master = document.AddMasterPage("Letterhead");
        document.AddTextFrame(master.Id, OfficeLength.Points(72), OfficeLength.Points(24), OfficeLength.Points(648), OfficeLength.Points(24), Paragraphs("Publication header"));
        document.SetPageMaster(document.Pages[0].Id, master.Id);
        string body = string.Concat(Enumerable.Repeat("An authored story stays complete across fixed pages. ", 25));
        PublisherTextFrame first = document.AddTextFrame(document.Pages[0].Id, OfficeLength.Points(72), OfficeLength.Points(72), OfficeLength.Points(180), OfficeLength.Points(36), Paragraphs(body));
        PublisherPage second = document.AddPage(master.Id);
        document.AddLinkedTextFrame(first.Id, second.Id, OfficeLength.Points(72), OfficeLength.Points(72), OfficeLength.Points(648), OfficeLength.Points(420));
        PublisherTable table = document.AddTable(second.Id, OfficeLength.Points(72), OfficeLength.Points(510), new OfficeLength[] { OfficeLength.Points(120D), OfficeLength.Points(90D) }, new OfficeLength[] { OfficeLength.Points(24D) });
        document.ReplaceTableCellParagraphs(table.Id, 0, 0, Paragraphs("Created value"));
        OfficeDocumentReadResult result = document.ReadDocument("authored.pub", new ReaderOptions { ComputeHashes = true, MaxChars = 256 });
        Assert.Contains("officeimo.reader.publisher", result.CapabilitiesUsed);
        Assert.DoesNotContain("officeimo.publisher.native-recovery", result.CapabilitiesUsed);
        Assert.All(result.Pages, page => Assert.Equal("publisher-authored-page", page.Location!.SourceBlockKind));
        string text = string.Concat(result.Blocks.Select(block => block.Text));
        Assert.Equal(1, text.Split(new[] { body }, StringSplitOptions.None).Length - 1);
        Assert.Equal(1, text.Split(new[] { "Publication header" }, StringSplitOptions.None).Length - 1);
        Assert.Equal(1, text.Split(new[] { "Created value" }, StringSplitOptions.None).Length - 1);
        ReaderTable current = Assert.Single(result.EnumerateTables());
        Assert.Equal("Created value", current.Rows[0][0]);
        Assert.Equal(2, current.Location!.PageNumber);
        Assert.Null(result.Source.SourceHash); Assert.Null(result.Source.Length);
    }

    [Fact]
    public void AppendedPagesKeepAuthoredLocationsInsideANativeBackedPublication() {
        string path = Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.Publisher.Tests", "Fixtures",
            "NativeComparison", "TextBlank", "native-textblank.pub");
        PublisherDocument document = PublisherDocument.Load(path);
        document.AddPage();
        OfficeDocumentReadResult result = document.ReadDocument("native-with-added-page.pub");
        Assert.Contains("officeimo.publisher.native-recovery", result.CapabilitiesUsed);
        Assert.Equal(new[] { "publisher-page", "publisher-page", "publisher-authored-page" },
            result.Pages.Select(page => page.Location!.SourceBlockKind));
        Assert.Equal(new int?[] { 1, 2, 3 }, result.Pages.Select(page => page.Number));
    }

    private static OfficeRichTextParagraph[] Paragraphs(string text) => new[] {
        new OfficeRichTextParagraph(new[] { new OfficeRichTextRun(text, OfficeLength.Points(10), OfficeColor.Black, fontFamily: "Arial") })
    };
}
