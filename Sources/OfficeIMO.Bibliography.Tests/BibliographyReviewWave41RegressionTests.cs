using System.Globalization;

namespace OfficeIMO.Bibliography.Tests;

public sealed class BibliographyReviewWave41RegressionTests {
    [Theory]
    [InlineData(BibliographyItemType.Book)]
    [InlineData(BibliographyItemType.ArticleJournal)]
    public void Canonical_NBIB_output_reopens_through_automatic_detection(BibliographyItemType type) {
        var document = BibliographyDocument.Create(new BibliographyCreateOptions { Format = BibliographyFormat.Nbib });
        var item = new BibliographyItem { Key = "123", Type = type, Title = "Detected" };
        item.Identifiers.Add(new BibliographyIdentifier("PMID", "123"));
        document.Items.Add(item);

        BibliographyWriteResult written = document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail });
        BibliographyDocument reopened = BibliographyDocument.Parse(written.Content);

        Assert.Equal(BibliographyFormat.Nbib, reopened.SourceFormat);
        Assert.Equal(type, Assert.Single(reopened.Items).Type);
    }

    [Fact]
    [Trait("Category", "ResourcePerformanceEvidence")]
#if BIBLIOGRAPHY_PERFORMANCE_EVIDENCE
    [Trait("Category", "Performance")]
#endif
    public void Date_component_scanning_retains_excess_fragments_as_a_literal() {
#if BIBLIOGRAPHY_PERFORMANCE_EVIDENCE
        const int fragments = 100_000;
#else
        const int fragments = 8;
#endif
        string value = string.Join("-", Enumerable.Repeat("1", fragments));
#if BIBLIOGRAPHY_PERFORMANCE_EVIDENCE && NET8_0_OR_GREATER
        long before = GC.GetAllocatedBytesForCurrentThread();
#endif
        BibliographyDate parsed = CodecMappings.ParseDate(BibliographyDateRole.Issued, value);
#if BIBLIOGRAPHY_PERFORMANCE_EVIDENCE && NET8_0_OR_GREATER
        long allocated = GC.GetAllocatedBytesForCurrentThread() - before;
        Assert.True(allocated < 1_000_000, $"Date parsing allocated {allocated} bytes.");
#endif
        Assert.Equal(value, parsed.Literal);
    }

    [Theory]
    [InlineData("TI  - Before\nPMID- 1", 0)]
    [InlineData("PT  - Mystery\nTI  - Before\nPMID- 1", 1)]
    public void NBIB_sources_without_recognized_publication_types_do_not_gain_synthetic_tags(string source, int expectedTypeTags) {
        BibliographyDocument document = BibliographyDocument.Parse(source, new BibliographyLoadOptions { Format = BibliographyFormat.Nbib });
        document.Items[0].Title = "After";

        BibliographyWriteResult written = document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail });
        int typeTags = written.Content.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries).Count(line => line.StartsWith("PT  -", StringComparison.Ordinal));

        Assert.Equal(expectedTypeTags, typeTags);
        Assert.Equal(BibliographyItemType.ArticleJournal, Assert.Single(BibliographyDocument.Parse(written.Content).Items).Type);
    }

    [Fact]
    public void Whitespace_CSL_keys_remain_diagnosed_when_a_native_id_is_retained() {
        BibliographyDocument document = BibliographyDocument.Parse("[{\"id\":123,\"type\":\"book\"}]", new BibliographyLoadOptions { Format = BibliographyFormat.CslJson });
        document.Items[0].Key = " ";

        BibliographyConversionLossException exception = Assert.Throws<BibliographyConversionLossException>(() =>
            document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail }));

        Assert.Contains(exception.Report.NativeDiagnostics, diagnostic => diagnostic.Code == "BIBCONV215" && diagnostic.Field == "key");
    }

    [Theory]
    [InlineData(BibliographyFormat.BibLatex, "@book{x, title={Before}, date={Spring }}")]
    [InlineData(BibliographyFormat.Ris, "TY  - JOUR\nID  - x\nTI  - Before\nPY  - Spring \nER  -")]
    [InlineData(BibliographyFormat.Nbib, "PT  - Journal Article\nTI  - Before\nDP  - Spring \nPMID- x")]
    [InlineData(BibliographyFormat.EndNoteXml, "<xml><records><record><rec-number>x</rec-number><ref-type name=\"Book\">6</ref-type><titles><title>Before</title></titles><dates><pub-dates><date>Spring </date></pub-dates></dates></record></records></xml>")]
    public void Parsed_literal_date_trailing_whitespace_round_trips_strictly(BibliographyFormat format, string source) {
        BibliographyDocument document = BibliographyDocument.Parse(source, new BibliographyLoadOptions { Format = format });
        BibliographyDate date = Assert.Single(document.Items[0].Dates);
        document.Items[0].Title = "After";

        BibliographyWriteResult written = document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail });
        BibliographyDate reopened = Assert.Single(BibliographyDocument.Parse(written.Content, new BibliographyLoadOptions { Format = format }).Items[0].Dates);

        Assert.Equal("Spring ", date.Literal);
        Assert.Equal("Spring ", reopened.Literal);
        Assert.DoesNotContain(written.Report.Diagnostics, diagnostic => diagnostic.Code == "BIBCONV246");
    }

    [Theory]
    [InlineData(17, BibliographyItemType.ArticleJournal)]
    [InlineData(6, BibliographyItemType.Book)]
    [InlineData(5, BibliographyItemType.Chapter)]
    [InlineData(47, BibliographyItemType.PaperConference)]
    [InlineData(27, BibliographyItemType.Report)]
    [InlineData(32, BibliographyItemType.Thesis)]
    [InlineData(12, BibliographyItemType.WebPage)]
    [InlineData(21, BibliographyItemType.Patent)]
    [InlineData(13, BibliographyItemType.Document)]
    public void Numeric_only_EndNote_reference_types_map_to_typed_items(int code, BibliographyItemType expected) {
        string source = "<xml><records><record><rec-number>1</rec-number><ref-type>" + code.ToString(CultureInfo.InvariantCulture) + "</ref-type></record></records></xml>";
        BibliographyDocument document = BibliographyDocument.Parse(source, new BibliographyLoadOptions { Format = BibliographyFormat.EndNoteXml });
        document.Items[0].Title = "Edited";

        BibliographyWriteResult written = document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail });
        BibliographyItem reopened = Assert.Single(BibliographyDocument.Parse(written.Content, new BibliographyLoadOptions { Format = BibliographyFormat.EndNoteXml }).Items);

        Assert.Equal(expected, reopened.Type);
        Assert.Equal(expected, document.Items[0].Type);
    }

    [Fact]
    public void Unsupported_numeric_EndNote_reference_types_block_strict_output() {
        const string source = "<xml><records><record><rec-number>1</rec-number><ref-type>999</ref-type></record></records></xml>";
        BibliographyDocument document = BibliographyDocument.Parse(source, new BibliographyLoadOptions { Format = BibliographyFormat.EndNoteXml });

        BibliographyConversionLossException exception = Assert.Throws<BibliographyConversionLossException>(() =>
            document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail }));

        Assert.Contains(exception.Report.NativeDiagnostics, diagnostic => diagnostic.Code == "BIBCONV200" && diagnostic.Field == "type");
    }

    [Theory]
    [InlineData("<custom>v</custom><isbn/>", "custom,isbn")]
    [InlineData("<titles><secondary-title>Journal</secondary-title></titles><custom>v</custom><periodical><full-title>Other</full-title></periodical>", "custom,periodical")]
    [InlineData("<custom>v</custom><urls><related-urls><url>one</url><url>two</url></related-urls></urls>", "custom,url")]
    public void EndNote_native_fields_follow_source_order(string fields, string expectedNames) {
        string source = "<xml><records><record><rec-number>1</rec-number><ref-type name=\"Book\">6</ref-type>" + fields + "</record></records></xml>";
        BibliographyDocument document = BibliographyDocument.Parse(source, new BibliographyLoadOptions { Format = BibliographyFormat.EndNoteXml });
        BibliographyItem item = Assert.Single(document.Items);

        Assert.Equal(expectedNames.Split(','), item.NativeFields.Select(static field => field.Name));
        item.Title = "Edited";
        BibliographyWriteResult written = document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail });
        BibliographyItem reopened = Assert.Single(BibliographyDocument.Parse(written.Content, new BibliographyLoadOptions { Format = BibliographyFormat.EndNoteXml }).Items);
        Assert.Equal(expectedNames.Split(','), reopened.NativeFields.Select(static field => field.Name));
    }

}
