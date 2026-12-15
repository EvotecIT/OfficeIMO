using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class WordLegacyFeatureOracleTests {
    [Fact]
    public void RunningStoriesNotesReviewListsAndSectionsAgreeWithWord() {
        string source = Path.Combine(AppContext.BaseDirectory, "Documents", "ExtendedDesktopLegacy", "FieldGuide.doc");
        using (var imported = WordDocument.Load(source)) AssertWorkshop(imported);
        string destination = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".docx");
        try {
            WordDocument.Convert(source, destination, new WordDocumentConversionOptions { LossPolicy = OfficeConversionLossPolicy.Allow });
            using var converted = WordDocument.Load(destination);
            AssertWorkshop(converted);
        } finally {
            File.Delete(destination);
        }
    }

    private static void AssertWorkshop(WordDocument document) {
        Assert.Contains(document.Sections[0].PageSetup.GetHeader(OfficeHeaderFooterKind.Default)!.Paragraphs, paragraph => paragraph.Text == "Workshop handbook");
        Assert.Contains(document.Sections[0].PageSetup.GetFooter(OfficeHeaderFooterKind.Default)!.Fields, field => field.FieldType == WordFieldType.Page);
        Assert.Contains("First-hand tally", Assert.Single(document.FootNotes).TextParagraphs!.Select(text => text.Trim()));
        Assert.Contains("Reviewed at the close", Assert.Single(document.EndNotes).TextParagraphs!.Select(text => text.Trim()));
        var review = document.InspectReview();
        Assert.Equal("Confirm the workshop sequence.", Assert.Single(review.Comments).Text);
        Assert.Contains(review.Revisions, revision => revision.AffectedText == "Added during review.");
        Assert.Equal(2, document.Sections.Count);
        Assert.Equal(OfficePageOrientation.Landscape, document.Sections[1].PageSetup.Orientation);
        Assert.Equal(new[] { "Count stock", "Check bins" }, document.Lists.SelectMany(list => list.ListItems).Select(item => item.Text));
        var toc = document.TableOfContents;
        Assert.NotNull(toc);
        var content = toc.SdtNode;
        const int W = OfficeXmlNamespaces.WordprocessingML;
        Assert.Contains(content.Descendants(W, "instrText"), node => node.InnerText.Trim() == "TOC \\o \"1-1\"");
        Assert.Equal("Field guide1", string.Concat(content.Descendants(W, "t").Select(text => text.InnerText)));
        Assert.Single(content.Descendants(W, "tab"), tab => tab.Parent.Is(W, "r"));
    }
}
