namespace OfficeIMO.Bibliography.Tests;

public sealed class BibliographyReviewWave27RegressionTests {
    [Theory]
    [InlineData("contributors")]
    [InlineData("titles")]
    [InlineData("periodical")]
    [InlineData("dates")]
    [InlineData("urls")]
    [InlineData("keywords")]
    public void Empty_EndNote_record_containers_survive_unrelated_strict_edits(string container) {
        string source = "<xml><records><record><rec-number>1</rec-number><ref-type name=\"Book\">6</ref-type><" + container + "/></record></records></xml>";
        BibliographyDocument document = BibliographyDocument.Parse(source, new BibliographyLoadOptions { Format = BibliographyFormat.EndNoteXml });
        document.Items[0].Publisher = "After";

        BibliographyWriteResult written = document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail });
        BibliographyItem reopened = Assert.Single(BibliographyDocument.Parse(written.Content, new BibliographyLoadOptions { Format = BibliographyFormat.EndNoteXml }).Items);

        Assert.Contains(reopened.NativeFields, field => field.Format == BibliographyFormat.EndNoteXml && string.Equals(field.Name, container, StringComparison.OrdinalIgnoreCase) && field.Value.Length == 0);
    }

    [Theory]
    [InlineData("isbn", "978-1-4028-9462-6")]
    [InlineData("issn", "2049-3630")]
    public void EndNote_identifier_scheme_casing_survives_strict_edits(string scheme, string value) {
        string source = "<xml><records><record><rec-number>1</rec-number><ref-type name=\"Book\">6</ref-type><titles><title>Before</title></titles><isbn type=\"" + scheme + "\">" + value + "</isbn></record></records></xml>";
        BibliographyDocument document = BibliographyDocument.Parse(source, new BibliographyLoadOptions { Format = BibliographyFormat.EndNoteXml });
        document.Items[0].Title = "After";

        BibliographyWriteResult written = document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail });
        BibliographyIdentifier reopened = Assert.Single(BibliographyDocument.Parse(written.Content, new BibliographyLoadOptions { Format = BibliographyFormat.EndNoteXml }).Items[0].Identifiers);

        Assert.Equal(scheme, reopened.Scheme);
        Assert.Contains("type=\"" + scheme + "\"", written.Content, StringComparison.Ordinal);
    }

    [Fact]
    public void Classic_BibTeX_month_only_dates_are_valid_partial_dates() {
        BibliographyDocument document = BibliographyDocument.Parse("@book{x, month={January}, title={Before}}", new BibliographyLoadOptions { Format = BibliographyFormat.BibTex });
        document.Items[0].Title = "After";

        BibliographyWriteResult written = document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail });
        BibliographyDate reopened = Assert.Single(BibliographyDocument.Parse(written.Content, new BibliographyLoadOptions { Format = BibliographyFormat.BibTex }).Items[0].Dates);

        Assert.Equal(1, reopened.Month);
        Assert.Null(reopened.Year);
        Assert.DoesNotContain(written.Report.Diagnostics, diagnostic => diagnostic.Code == "BIBCONV218");
    }


    [Fact]
    [Trait("Category", "ResourcePerformanceEvidence")]
#if BIBLIOGRAPHY_PERFORMANCE_EVIDENCE
    [Trait("Category", "Performance")]
#endif
    public void EndNote_offset_mapping_remains_exact_when_lookups_move_backward() {
#if BIBLIOGRAPHY_PERFORMANCE_EVIDENCE
        const int lines = 2_000_000;
#else
        const int lines = 32;
#endif
        string source = new string('\n', lines);
#if !BIBLIOGRAPHY_PERFORMANCE_EVIDENCE || NET472
        var offsets = new EndNoteSourceOffsetMap(source, 0, CancellationToken.None);
#else
        long before = GC.GetAllocatedBytesForCurrentThread();
        var offsets = new EndNoteSourceOffsetMap(source, 0, CancellationToken.None);
        long allocated = GC.GetAllocatedBytesForCurrentThread() - before;
        Assert.True(allocated < 128 * 1024, $"EndNote offset mapping allocated {allocated:N0} bytes before lookup.");
#endif

        Assert.Equal(source.Length, offsets.GetOffset(new FixedLineInfo(source.Length + 1, 1)));
        Assert.Equal(1, offsets.GetOffset(new FixedLineInfo(2, 1)));
    }

    [Fact]
    public void EndNote_offset_mapping_observes_cancellation_after_construction() {
        string source = new string('\n', 8);
        using var cancellation = new CancellationTokenSource();
        var offsets = new EndNoteSourceOffsetMap(source, 0, cancellation.Token);
        cancellation.Cancel();

        Assert.Throws<OperationCanceledException>(() => offsets.GetOffset(new FixedLineInfo(source.Length + 1, 1)));
    }

    private sealed class FixedLineInfo : System.Xml.IXmlLineInfo {
        internal FixedLineInfo(int lineNumber, int linePosition) {
            LineNumber = lineNumber;
            LinePosition = linePosition;
        }

        public bool HasLineInfo() => true;
        public int LineNumber { get; }
        public int LinePosition { get; }
    }
}
