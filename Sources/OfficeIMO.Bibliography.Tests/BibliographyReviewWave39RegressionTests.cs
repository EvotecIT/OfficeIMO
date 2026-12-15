namespace OfficeIMO.Bibliography.Tests;

public sealed class BibliographyReviewWave39RegressionTests {

    [Fact]
    public void Unknown_EndNote_native_types_survive_strict_same_format_edits() {
        const string source = "<xml><records><record><rec-number>1</rec-number><ref-type name=\"Custom Type\">13</ref-type><titles><title>Before</title></titles></record></records></xml>";
        BibliographyDocument document = BibliographyDocument.Parse(source, new BibliographyLoadOptions { Format = BibliographyFormat.EndNoteXml });
        document.Items[0].Title = "After";

        BibliographyWriteResult written = document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail });
        BibliographyItem reopened = Assert.Single(BibliographyDocument.Parse(written.Content, new BibliographyLoadOptions { Format = BibliographyFormat.EndNoteXml }).Items);

        Assert.Equal(BibliographyItemType.Unknown, reopened.Type);
        Assert.Equal("Custom Type", reopened.NativeType);
    }

    [Fact]
    public void EndNote_custom_root_detection_enforces_the_configured_nesting_limit() {
        const string source = "<library><extension><one><two/></one></extension><records/></library>";
        var options = new BibliographyLoadOptions { MaxNestingDepth = 2 };

        Assert.Throws<InvalidDataException>(() => BibliographyDocument.Parse(source, options));
    }

    [Theory]
    [InlineData(BibliographyFormat.BibLatex)]
    [InlineData(BibliographyFormat.Ris)]
    [InlineData(BibliographyFormat.Nbib)]
    [InlineData(BibliographyFormat.EndNoteXml)]
    public void Syntactically_valid_non_calendar_dates_round_trip_strictly(BibliographyFormat format) {
        var document = BibliographyDocument.Create(new BibliographyCreateOptions { Format = format });
        var item = new BibliographyItem { Key = "123", Type = BibliographyItemType.Book, Title = "Dates" };
        item.Dates.Add(new BibliographyDate { Role = BibliographyDateRole.Issued, Year = 2023, Month = 2, Day = 31 });
        if (format == BibliographyFormat.Nbib) item.Identifiers.Add(new BibliographyIdentifier("PMID", "123"));
        document.Items.Add(item);

        BibliographyWriteResult written = document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail });
        BibliographyDate reopened = Assert.Single(Assert.Single(BibliographyDocument.Parse(written.Content, new BibliographyLoadOptions { Format = format }).Items).Dates);

        Assert.Equal(2023, reopened.Year);
        Assert.Equal(2, reopened.Month);
        Assert.Equal(31, reopened.Day);
    }

    [Theory]
    [InlineData("{\"a\": 1}")]
    [InlineData("[1, 2]")]
    [InlineData("{\"edited\":true}")]
    public void Edited_CSL_aggregate_native_values_preserve_their_formatting(string editedValue) {
        BibliographyDocument document = BibliographyDocument.Parse("[{\"id\":\"x\",\"type\":\"book\",\"custom\":{\"before\":true}}]", new BibliographyLoadOptions { Format = BibliographyFormat.CslJson });
        BibliographyNativeField field = Assert.Single(document.Items[0].NativeFields);
        field.Value = editedValue;

        BibliographyWriteResult written = document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail });
        BibliographyNativeField reopened = Assert.Single(Assert.Single(BibliographyDocument.Parse(written.Content, new BibliographyLoadOptions { Format = BibliographyFormat.CslJson }).Items).NativeFields);

        Assert.Equal(editedValue, reopened.Value);
        Assert.Equal(editedValue, reopened.RawValue);
        Assert.DoesNotContain(written.Report.Diagnostics, diagnostic => diagnostic.Code == "BIBCONV126");
    }

    [Fact]
    public void Duplicate_EndNote_root_attribute_carriers_are_diagnosed_before_omission() {
        const string source = "<xml first=\"1\"><records><record><rec-number>1</rec-number><ref-type name=\"Book\">6</ref-type></record></records></xml>";
        BibliographyDocument document = BibliographyDocument.Parse(source, new BibliographyLoadOptions { Format = BibliographyFormat.EndNoteXml });
        document.NativeEntries.Add(new BibliographyNativeEntry(BibliographyFormat.EndNoteXml, "attributes", "<xml second=\"2\" />", "xml"));

        BibliographyConversionLossException exception = Assert.Throws<BibliographyConversionLossException>(() =>
            document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail }));

        Assert.Contains(exception.Report.NativeDiagnostics, diagnostic => diagnostic.Code == "BIBCONV248" && diagnostic.Field == "xml");
    }
}
