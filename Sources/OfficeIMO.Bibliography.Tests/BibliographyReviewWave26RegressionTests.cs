namespace OfficeIMO.Bibliography.Tests;

public sealed class BibliographyReviewWave26RegressionTests {
    [Theory]
    [InlineData("author")]
    [InlineData("editor")]
    [InlineData("translator")]
    [InlineData("recipient")]
    [InlineData("interviewer")]
    [InlineData("composer")]
    [InlineData("collection-editor")]
    public void Empty_CSL_contributor_arrays_survive_unrelated_strict_edits(string property) {
        string source = "[{\"id\":\"x\",\"type\":\"book\",\"title\":\"Before\",\"" + property + "\":[]}]";
        BibliographyDocument document = BibliographyDocument.Parse(source, new BibliographyLoadOptions { Format = BibliographyFormat.CslJson });
        document.Items[0].Title = "After";

        BibliographyWriteResult written = document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail });
        BibliographyItem reopened = Assert.Single(BibliographyDocument.Parse(written.Content, new BibliographyLoadOptions { Format = BibliographyFormat.CslJson }).Items);

        BibliographyNativeField field = Assert.Single(reopened.NativeFields, candidate => candidate.Name == property);
        Assert.Equal("[]", field.RawValue);
    }

    [Theory]
    [InlineData(BibliographyFormat.Ris, "contributors")]
    [InlineData(BibliographyFormat.Ris, "identifiers")]
    [InlineData(BibliographyFormat.Ris, "keywords")]
    [InlineData(BibliographyFormat.Ris, "notes")]
    [InlineData(BibliographyFormat.Nbib, "contributors")]
    [InlineData(BibliographyFormat.Nbib, "identifiers")]
    [InlineData(BibliographyFormat.Nbib, "keywords")]
    [InlineData(BibliographyFormat.Nbib, "notes")]
    public void Tagged_collection_serialization_observes_cancellation(BibliographyFormat format, string collection) {
        var document = BibliographyDocument.Create(new BibliographyCreateOptions { Format = format });
        var item = new BibliographyItem { Key = "x", Type = format == BibliographyFormat.Nbib ? BibliographyItemType.ArticleJournal : BibliographyItemType.Book };
        string value = new string('x', 64 * 1024 * 1024);
        if (collection == "contributors") item.AddContributor(new BibliographyContributor(BibliographyContributorRole.Author, new BibliographyName { Family = value }));
        else if (collection == "identifiers") item.AddIdentifier(new BibliographyIdentifier("custom", value));
        else if (collection == "keywords") item.Keywords = item.Keywords.Append(value).ToArray();
        else item.Notes = item.Notes.Append(value).ToArray();
        if (format == BibliographyFormat.Nbib) item.AddIdentifier(new BibliographyIdentifier("PMID", "x"), 0);
        document.AddItem(item);
        BibliographyCancellationTest.AssertObserved(token => {
            if (format == BibliographyFormat.Ris) TaggedCodec.WriteRis(document, new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical }, new BibliographyConversionReport(), token);
            else TaggedCodec.WriteNbib(document, new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical }, new BibliographyConversionReport(), token);
        });
    }

    [Theory]
    [InlineData(BibliographyFormat.BibLatex)]
    [InlineData(BibliographyFormat.Ris)]
    [InlineData(BibliographyFormat.Nbib)]
    [InlineData(BibliographyFormat.EndNoteXml)]
    public void Null_valued_empty_dates_are_diagnosed_before_strict_output(BibliographyFormat format) {
        var document = BibliographyDocument.Create(new BibliographyCreateOptions { Format = format });
        var item = new BibliographyItem { Key = "1", Type = format == BibliographyFormat.Nbib ? BibliographyItemType.ArticleJournal : BibliographyItemType.Book };
        item.AddDate(new BibliographyDate { Role = BibliographyDateRole.Issued });
        if (format == BibliographyFormat.Nbib) item.AddIdentifier(new BibliographyIdentifier("PMID", "1"));
        document.AddItem(item);

        BibliographyConversionLossException exception = Assert.Throws<BibliographyConversionLossException>(() =>
            document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail }));

        Assert.Contains(exception.Report.NativeDiagnostics, diagnostic => diagnostic.Code == "BIBCONV242" && diagnostic.Field == "dates.Issued");
    }


    [Fact]
    public void EndNote_preserves_distinct_nonnumeric_year_and_publication_date_components() {
        const string source = "<xml><records><record><rec-number>1</rec-number><ref-type name=\"Book\">6</ref-type><titles><title>Before</title></titles><dates><year>n.d.</year><pub-dates><date>Spring</date></pub-dates></dates></record></records></xml>";
        BibliographyDocument document = BibliographyDocument.Parse(source, new BibliographyLoadOptions { Format = BibliographyFormat.EndNoteXml });
        document.Items[0].Title = "After";

        BibliographyWriteResult written = document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail });
        BibliographyItem reopened = Assert.Single(BibliographyDocument.Parse(written.Content, new BibliographyLoadOptions { Format = BibliographyFormat.EndNoteXml }).Items);

        BibliographyDate date = Assert.Single(reopened.Dates);
        Assert.Equal("Spring", date.Literal);
        Assert.Contains(date.NativeFields, field => field.Format == BibliographyFormat.EndNoteXml && field.Name == "year" && field.Value == "n.d.");
    }
}
