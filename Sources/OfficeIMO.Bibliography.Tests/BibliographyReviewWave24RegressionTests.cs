namespace OfficeIMO.Bibliography.Tests;

public sealed class BibliographyReviewWave24RegressionTests {
    [Fact]
    public void CSL_canonical_edits_preserve_recognized_native_type_spelling() {
        BibliographyDocument document = BibliographyDocument.Parse("[{\"id\":\"x\",\"type\":\"JOUR\",\"title\":\"Before\"}]", new BibliographyLoadOptions { Format = BibliographyFormat.CslJson });
        document.Items[0].Title = "After";

        BibliographyWriteResult written = document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail });
        BibliographyItem reopened = Assert.Single(BibliographyDocument.Parse(written.Content, new BibliographyLoadOptions { Format = BibliographyFormat.CslJson }).Items);

        Assert.Equal("JOUR", reopened.NativeType);
        Assert.Contains("\"type\": \"JOUR\"", written.Content, StringComparison.Ordinal);
    }

    [Fact]
    public void RIS_canonical_edits_preserve_recognized_native_type_spelling() {
        BibliographyDocument document = BibliographyDocument.Parse("TY  - jour\nID  - x\nTI  - Before\nER  -\n", new BibliographyLoadOptions { Format = BibliographyFormat.Ris });
        document.Items[0].Title = "After";

        BibliographyWriteResult written = document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail });
        BibliographyItem reopened = Assert.Single(BibliographyDocument.Parse(written.Content, new BibliographyLoadOptions { Format = BibliographyFormat.Ris }).Items);

        Assert.Equal("jour", reopened.NativeType);
        Assert.StartsWith("TY  - jour\n", written.Content, StringComparison.Ordinal);
    }

    [Fact]
    public void Blank_CSL_identifiers_remain_native_after_other_edits() {
        BibliographyDocument document = BibliographyDocument.Parse("[{\"id\":\"x\",\"type\":\"book\",\"DOI\":\"\",\"title\":\"Before\"}]", new BibliographyLoadOptions { Format = BibliographyFormat.CslJson });
        document.Items[0].Title = "After";

        BibliographyWriteResult written = document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail });
        BibliographyItem reopened = Assert.Single(BibliographyDocument.Parse(written.Content, new BibliographyLoadOptions { Format = BibliographyFormat.CslJson }).Items);

        Assert.Empty(reopened.Identifiers);
        BibliographyNativeField native = Assert.Single(reopened.NativeFields, field => field.Name == "DOI");
        Assert.Equal(string.Empty, native.Value);
    }


    [Fact]
    public void Invalid_UTF16_in_CSL_input_is_rejected_before_replacement() {
        string source = "[{\"id\":\"x\",\"title\":\"" + '\ud800' + "\"}]";

        BibliographyDocument read = BibliographyDocument.Parse(source, new BibliographyLoadOptions { Format = BibliographyFormat.CslJson });

        Assert.Empty(read.Items);
        Assert.Contains(read.Diagnostics, diagnostic => diagnostic.Code == "BIBCSL002" && diagnostic.Severity == OfficeDiagnosticSeverity.Error);
    }

    [Theory]
    [InlineData("isbn")]
    [InlineData("electronic-resource-num")]
    [InlineData("accession-num")]
    public void Empty_EndNote_identifier_elements_reopen_after_strict_edits(string elementName) {
        string source = "<xml><records><record><rec-number>1</rec-number><ref-type name=\"Book\">6</ref-type><titles><title>Before</title></titles><" + elementName + "/></record></records></xml>";
        BibliographyDocument document = BibliographyDocument.Parse(source, new BibliographyLoadOptions { Format = BibliographyFormat.EndNoteXml });
        document.Items[0].Title = "After";

        BibliographyWriteResult written = document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail });
        BibliographyItem reopened = Assert.Single(BibliographyDocument.Parse(written.Content, new BibliographyLoadOptions { Format = BibliographyFormat.EndNoteXml }).Items);

        Assert.Contains(reopened.NativeFields, field => string.Equals(field.Name, elementName, StringComparison.OrdinalIgnoreCase) && field.Value.Length == 0);
    }

    [Fact]
    public void Bib_macro_expansion_is_bounded_cumulatively() {
        string large = new string('x', 100);
        string source = "@string{a={" + large + "}}\n" + string.Join("\n", Enumerable.Range(0, 8).Select(index => "@string{s" + index + "=a}"));

        BibliographyDocument read = BibliographyDocument.Parse(source, new BibliographyLoadOptions { MaxInputCharacters = 512, Format = BibliographyFormat.BibLatex });

        Assert.Contains(read.Diagnostics, diagnostic => diagnostic.Code == "BIBLIM001" && diagnostic.Message.Contains("cumulative expanded", StringComparison.Ordinal));
    }

    [Fact]
    public void Bib_contributor_serialization_observes_cancellation() {
        var document = BibliographyDocument.Create(new BibliographyCreateOptions { Format = BibliographyFormat.BibLatex });
        var item = new BibliographyItem { Key = "x", Type = BibliographyItemType.Book };
        for (int index = 0; index < 200_000; index++) item.Contributors.Add(new BibliographyContributor(BibliographyContributorRole.Author, new BibliographyName { Family = "Family" + index }));
        document.Items.Add(item);
        BibliographyCancellationTest.AssertObserved(token =>
            BibCodec.Write(document, BibliographyFormat.BibLatex, new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical }, new BibliographyConversionReport(), token));
    }
}
