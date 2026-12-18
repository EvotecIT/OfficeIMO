namespace OfficeIMO.Bibliography.Tests;

public sealed class BibliographyReviewWave40RegressionTests {
    [Fact]
    public void Recognized_CSL_native_type_cannot_retype_an_unknown_item_during_strict_reopen() {
        var document = BibliographyDocument.Create(new BibliographyCreateOptions { Format = BibliographyFormat.CslJson });
        document.AddItem(new BibliographyItem { Key = "x", Type = BibliographyItemType.Unknown, NativeType = "article-journal" });

        BibliographyConversionLossException exception = Assert.Throws<BibliographyConversionLossException>(() =>
            document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail }));

        Assert.Contains(exception.Report.NativeDiagnostics, diagnostic => diagnostic.Code == "BIBCONV200" && diagnostic.Field == "type");
    }

    [Fact]
    public void Additional_EndNote_record_attribute_carriers_are_diagnosed_and_omitted() {
        const string source = "<xml><records><record first=\"1\"><rec-number>1</rec-number><ref-type name=\"Book\">6</ref-type></record></records></xml>";
        BibliographyDocument document = BibliographyDocument.Parse(source, new BibliographyLoadOptions { Format = BibliographyFormat.EndNoteXml });
        document.Items[0].AddNativeField(new BibliographyNativeField(BibliographyFormat.EndNoteXml, "@record-attributes", "<record second=\"2\" />"));

        BibliographyWriteResult permissive = document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical });
        BibliographyConversionLossException strict = Assert.Throws<BibliographyConversionLossException>(() =>
            document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail }));
        BibliographyNativeField reopened = Assert.Single(Assert.Single(BibliographyDocument.Parse(permissive.Content, new BibliographyLoadOptions { Format = BibliographyFormat.EndNoteXml }).Items).NativeFields,
            field => field.Name == "@record-attributes");

        Assert.Contains("first=\"1\"", reopened.Value, StringComparison.Ordinal);
        Assert.DoesNotContain("second=\"2\"", permissive.Content, StringComparison.Ordinal);
        Assert.Contains(strict.Report.NativeDiagnostics, diagnostic => diagnostic.Code == "BIBCONV249" && diagnostic.Field == "@record-attributes");
    }

    [Theory]
    [InlineData("titles", "<title>Second title</title>", "Second title")]
    [InlineData("periodical", "<full-title>Second journal</full-title>", "Second journal")]
    [InlineData("contributors", "<authors><author>Second, Author</author></authors>", "Second, Author")]
    [InlineData("dates", "<year>2027</year>", "2027")]
    [InlineData("keywords", "<keyword>second-keyword</keyword>", "second-keyword")]
    public void Retained_EndNote_containers_cannot_restore_cleared_typed_owners(string container, string nested, string marker) {
        string first = FirstContainer(container);
        string source = "<xml><records><record><rec-number>1</rec-number><ref-type name=\"Book\">6</ref-type>" + first + "<" + container + ">" + nested + "</" + container + "></record></records></xml>";
        BibliographyDocument document = BibliographyDocument.Parse(source, new BibliographyLoadOptions { Format = BibliographyFormat.EndNoteXml });
        BibliographyItem item = Assert.Single(document.Items);
        ClearOwner(item, container);

        BibliographyWriteResult permissive = document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical });
        BibliographyConversionLossException strict = Assert.Throws<BibliographyConversionLossException>(() =>
            document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail }));

        Assert.DoesNotContain(marker, permissive.Content, StringComparison.Ordinal);
        Assert.Contains(strict.Report.NativeDiagnostics, diagnostic => diagnostic.Code == "BIBCONV123" && diagnostic.Field == container);
    }

    private static string FirstContainer(string container) {
        switch (container) {
            case "titles": return "<titles><title>First title</title></titles>";
            case "periodical": return "<periodical><full-title>First journal</full-title></periodical>";
            case "contributors": return "<contributors><authors><author>First, Author</author></authors></contributors>";
            case "dates": return "<dates><year>2026</year></dates>";
            case "urls": return "<urls><related-urls><url>https://first.example</url></related-urls></urls>";
            case "keywords": return "<keywords><keyword>first-keyword</keyword></keywords>";
            default: throw new ArgumentOutOfRangeException(nameof(container));
        }
    }

    private static void ClearOwner(BibliographyItem item, string container) {
        switch (container) {
            case "titles": item.Title = null; item.ContainerTitle = null; item.CollectionTitle = null; break;
            case "periodical": item.ContainerTitle = null; break;
            case "contributors": foreach (BibliographyContributor contributor in item.Contributors.ToArray()) item.RemoveContributor(contributor); break;
            case "dates": foreach (BibliographyDate date in item.Dates.ToArray()) item.RemoveDate(date); break;
            case "urls": item.Url = null; break;
            case "keywords": item.Keywords = Array.Empty<string>(); break;
            default: throw new ArgumentOutOfRangeException(nameof(container));
        }
    }
}
