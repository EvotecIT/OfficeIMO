namespace OfficeIMO.Bibliography.Tests;

public sealed class BibliographyReviewWave28RegressionTests {
    [Fact]
    public void EndNote_writer_honors_precanceled_tokens() {
        var document = BibliographyDocument.Create(new BibliographyCreateOptions { Format = BibliographyFormat.EndNoteXml });
        document.Items.Add(new BibliographyItem { Key = "1", Type = BibliographyItemType.Book });
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();

        Assert.Throws<OperationCanceledException>(() =>
            EndNoteXmlCodec.Write(document, new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical }, new BibliographyConversionReport(), cancellation.Token));
    }

    [Theory]
    [InlineData(BibliographyFormat.Nbib, "publisher")]
    [InlineData(BibliographyFormat.Nbib, "publisher-place")]
    [InlineData(BibliographyFormat.Nbib, "edition")]
    [InlineData(BibliographyFormat.Nbib, "URL")]
    [InlineData(BibliographyFormat.Nbib, "collection-title")]
    [InlineData(BibliographyFormat.Ris, "collection-title")]
    public void Empty_unsupported_tagged_properties_are_diagnosed_before_strict_output(BibliographyFormat format, string field) {
        var document = BibliographyDocument.Create(new BibliographyCreateOptions { Format = format });
        var item = new BibliographyItem { Key = "1", Type = format == BibliographyFormat.Nbib ? BibliographyItemType.ArticleJournal : BibliographyItemType.Book };
        if (format == BibliographyFormat.Nbib) item.Identifiers.Add(new BibliographyIdentifier("PMID", "1"));
        switch (field) {
            case "publisher": item.Publisher = string.Empty; break;
            case "publisher-place": item.PublisherPlace = string.Empty; break;
            case "edition": item.Edition = string.Empty; break;
            case "URL": item.Url = string.Empty; break;
            case "collection-title": item.CollectionTitle = string.Empty; break;
        }
        document.Items.Add(item);

        BibliographyConversionLossException exception = Assert.Throws<BibliographyConversionLossException>(() =>
            document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail }));

        Assert.Contains(exception.Report.NativeDiagnostics, diagnostic => diagnostic.Code == "BIBCONV203" && diagnostic.Field == field);
    }

    [Theory]
    [InlineData("contributors", "<contributors><author>Jane Doe</author></contributors>", "Jane Doe")]
    [InlineData("contributors", "<contributors><reviewers><author>Jane Doe</author></reviewers></contributors>", "Jane Doe")]
    [InlineData("dates", "<dates><date>2026</date></dates>", "2026")]
    [InlineData("urls", "<urls><url>https://example.com</url></urls>", "https://example.com")]
    [InlineData("keywords", "<keywords><wrapper><keyword>alpha</keyword></wrapper></keywords>", "alpha")]
    public void Unsupported_EndNote_container_shapes_remain_native(string container, string unsupportedXml, string marker) {
        string source = "<xml><records><record><rec-number>1</rec-number><ref-type name=\"Book\">6</ref-type><titles><title>Before</title></titles>" + unsupportedXml + "</record></records></xml>";
        BibliographyDocument document = BibliographyDocument.Parse(source, new BibliographyLoadOptions { Format = BibliographyFormat.EndNoteXml });
        BibliographyItem item = Assert.Single(document.Items);
        AssertUnsupportedOwnerIsEmpty(item, container);
        Assert.Contains(item.NativeFields, field => field.Format == BibliographyFormat.EndNoteXml && field.Name == container && field.RawValue!.Contains(marker, StringComparison.Ordinal));
        item.Title = "After";

        BibliographyWriteResult written = document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail });
        BibliographyItem reopened = Assert.Single(BibliographyDocument.Parse(written.Content, new BibliographyLoadOptions { Format = BibliographyFormat.EndNoteXml }).Items);

        AssertUnsupportedOwnerIsEmpty(reopened, container);
        Assert.Contains(reopened.NativeFields, field => field.Name == container && field.RawValue!.Contains(marker, StringComparison.Ordinal));
    }

    private static void AssertUnsupportedOwnerIsEmpty(BibliographyItem item, string container) {
        if (container == "contributors") Assert.Empty(item.Contributors);
        else if (container == "dates") Assert.Empty(item.Dates);
        else if (container == "urls") Assert.Null(item.Url);
        else if (container == "keywords") Assert.Empty(item.Keywords);
    }
}
