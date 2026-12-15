namespace OfficeIMO.Bibliography.Tests;

public sealed class BibliographyRichTextConversionTests {
    [Theory]
    [InlineData(BibliographyFormat.BibTex)]
    [InlineData(BibliographyFormat.BibLatex)]
    [InlineData(BibliographyFormat.Ris)]
    [InlineData(BibliographyFormat.EndNoteXml)]
    public void CrossFormatExportReportsLiteralCslRichTextSemantics(BibliographyFormat target) {
        const string source = "[{\"id\":\"x\",\"type\":\"book\",\"title\":\"<i>Italic</i> &amp; meaning\"}]";
        BibliographyDocument document = BibliographyDocument.Parse(source, new BibliographyLoadOptions { Format = BibliographyFormat.CslJson });
        Assert.Equal(source, document.Write().Content);
        BibliographyWriteResult result = document.Write(new BibliographySaveOptions { Format = target, Mode = BibliographyWriterMode.Canonical });
        Assert.True(result.Report.HasLoss);
        Assert.Contains(result.Report.NativeDiagnostics, diagnostic => diagnostic.Code == "BIBCONV252" && diagnostic.Field == "title");
        Assert.Throws<BibliographyConversionLossException>(() => document.Write(new BibliographySaveOptions { Format = target, LossPolicy = OfficeLossPolicy.Fail }));
        Assert.False(document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail }).Report.HasLoss);
    }

    [Fact]
    public void BibCaseProtectionIsExplicitWhenExportedToCsl() {
        BibliographyDocument document = BibliographyDocument.Parse("@book{x,title={A {DNA} study}}", new BibliographyLoadOptions { Format = BibliographyFormat.BibLatex });
        BibliographyWriteResult result = document.Write(new BibliographySaveOptions { Format = BibliographyFormat.CslJson });
        Assert.Contains(result.Report.NativeDiagnostics, diagnostic => diagnostic.Code == "BIBCONV252" && diagnostic.Field == "title");
        Assert.Equal("A {DNA} study", document.Items[0].Title);
    }
}
