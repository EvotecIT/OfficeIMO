using System.Xml;

namespace OfficeIMO.Bibliography.Tests;

public sealed class BibliographyReviewWave31RegressionTests {
    [Theory]
    [InlineData("utf16-le", false)]
    [InlineData("utf16-be", false)]
    [InlineData("utf32-le", false)]
    [InlineData("utf32-be", false)]
    [InlineData("utf16-le", true)]
    [InlineData("utf16-be", true)]
    [InlineData("utf32-le", true)]
    [InlineData("utf32-be", true)]
    public void BOMless_UTF_XML_is_detected(string encodingName, bool declaration) {
        Encoding encoding = CreateBomlessEncoding(encodingName);
        string title = declaration ? "Encoded" : "Detected";
        string prefix = declaration ? $"<?xml version=\"1.0\" encoding=\"{encoding.WebName}\"?>" : " \n";
        string source = prefix + "<xml><records><record><rec-number>1</rec-number><ref-type name=\"Book\">6</ref-type><titles><title>" + title + "</title></titles></record></records></xml>";
        using var stream = new MemoryStream(encoding.GetBytes(source));

        BibliographyDocument read = BibliographyDocument.Load(stream, new BibliographyLoadOptions { Format = BibliographyFormat.EndNoteXml });

        Assert.Equal(title, Assert.Single(read.Items).Title);
        Assert.False(read.HasErrors);
        Assert.DoesNotContain(read.Diagnostics, diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Error);
    }

    [Theory]
    [InlineData(BibliographyFormat.Ris)]
    [InlineData(BibliographyFormat.Nbib)]
    [InlineData(BibliographyFormat.EndNoteXml)]
    public void Leading_whitespace_in_literal_names_is_diagnosed(BibliographyFormat format) {
        var document = BibliographyDocument.Create(new BibliographyCreateOptions { Format = format });
        var item = new BibliographyItem { Key = "1", Type = BibliographyItemType.Book };
        item.Contributors.Add(new BibliographyContributor(BibliographyContributorRole.Author, new BibliographyName { Literal = " Acme" }));
        if (format == BibliographyFormat.Nbib) item.Identifiers.Add(new BibliographyIdentifier("PMID", "1"));
        document.Items.Add(item);

        BibliographyConversionLossException exception = Assert.Throws<BibliographyConversionLossException>(() =>
            document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail }));

        Assert.Contains(exception.Report.NativeDiagnostics, diagnostic => diagnostic.Code == "BIBCONV243" && diagnostic.Field == "contributors");
    }



    [Theory]
    [InlineData(BibliographyFormat.Ris, BibliographyDateRole.Issued)]
    [InlineData(BibliographyFormat.Ris, BibliographyDateRole.Accessed)]
    [InlineData(BibliographyFormat.Nbib, BibliographyDateRole.Issued)]
    public void Tagged_date_ranges_survive_strict_canonical_output(BibliographyFormat format, BibliographyDateRole role) {
        var document = BibliographyDocument.Create(new BibliographyCreateOptions { Format = format });
        var item = new BibliographyItem { Key = "1", Type = BibliographyItemType.ArticleJournal };
        item.Dates.Add(new BibliographyDate { Role = role, Year = 2020, Month = 2, Day = 3, EndYear = 2021, EndMonth = 4, EndDay = 5 });
        if (format == BibliographyFormat.Nbib) item.Identifiers.Add(new BibliographyIdentifier("PMID", "1"));
        document.Items.Add(item);

        BibliographyWriteResult written = document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail });
        BibliographyDate reopened = Assert.Single(BibliographyDocument.Parse(written.Content, new BibliographyLoadOptions { Format = format }).Items[0].Dates);

        Assert.Equal(role, reopened.Role);
        Assert.Equal(2020, reopened.Year);
        Assert.Equal(2, reopened.Month);
        Assert.Equal(3, reopened.Day);
        Assert.Equal(2021, reopened.EndYear);
        Assert.Equal(4, reopened.EndMonth);
        Assert.Equal(5, reopened.EndDay);
        Assert.DoesNotContain(written.Report.Diagnostics, diagnostic => diagnostic.Code == "BIBCONV219");
    }

    [Fact]
    public void CSL_identifier_value_whitespace_survives_strict_canonical_edits() {
        const string source = "[{\"id\":\"x\",\"type\":\"book\",\"title\":\"Before\",\"DOI\":\" 10.1000/example \"}]";
        BibliographyDocument document = BibliographyDocument.Parse(source, new BibliographyLoadOptions { Format = BibliographyFormat.CslJson });
        Assert.Equal(" 10.1000/example ", Assert.Single(document.Items[0].Identifiers).Value);
        document.Items[0].Title = "After";

        BibliographyWriteResult written = document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail });
        BibliographyIdentifier reopened = Assert.Single(BibliographyDocument.Parse(written.Content, new BibliographyLoadOptions { Format = BibliographyFormat.CslJson }).Items[0].Identifiers);

        Assert.Equal(" 10.1000/example ", reopened.Value);
    }

    [Fact]
    public void Identifier_value_setters_preserve_nonempty_source_whitespace() {
        var identifier = new BibliographyIdentifier(" DOI ", " value ");
        var item = new BibliographyItem();
        item.Identifiers.Add(identifier);

        Assert.Equal("DOI", identifier.Scheme);
        Assert.Equal(" value ", identifier.Value);
        item.SetIdentifier(" doi ", " replacement ");
        Assert.Equal(" replacement ", identifier.Value);
    }

    [Fact]
    public void NBIB_qualified_identifier_whitespace_is_rejected_before_strict_output() {
        var document = BibliographyDocument.Create(new BibliographyCreateOptions { Format = BibliographyFormat.Nbib });
        var item = new BibliographyItem { Key = "1", Type = BibliographyItemType.ArticleJournal };
        item.Identifiers.Add(new BibliographyIdentifier("PMID", "1"));
        item.Identifiers.Add(new BibliographyIdentifier("DOI", "10.1000/example "));
        document.Items.Add(item);

        BibliographyConversionLossException exception = Assert.Throws<BibliographyConversionLossException>(() =>
            document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail }));

        Assert.Contains(exception.Report.NativeDiagnostics, diagnostic => diagnostic.Code == "BIBCONV232" && diagnostic.Field == "identifiers.DOI");
    }

    private static Encoding CreateBomlessEncoding(string name) {
        switch (name) {
            case "utf16-le": return new UnicodeEncoding(false, false, true);
            case "utf16-be": return new UnicodeEncoding(true, false, true);
            case "utf32-le": return new UTF32Encoding(false, false, true);
            case "utf32-be": return new UTF32Encoding(true, false, true);
            default: throw new ArgumentOutOfRangeException(nameof(name));
        }
    }

}
