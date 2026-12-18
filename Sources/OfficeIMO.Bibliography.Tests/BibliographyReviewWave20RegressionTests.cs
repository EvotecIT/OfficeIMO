namespace OfficeIMO.Bibliography.Tests;

public sealed class BibliographyReviewWave20RegressionTests {
    [Theory]
    [InlineData("")]
    [InlineData(" ")]
    public void Blank_CSL_keywords_remain_distinct_from_an_absent_list(string keyword) {
        var document = BibliographyDocument.Create(new BibliographyCreateOptions { Format = BibliographyFormat.CslJson });
        var item = new BibliographyItem { Key = "x", Type = BibliographyItemType.Book, Title = "Keywords" };
        item.Keywords = item.Keywords.Append(keyword).ToArray();
        document.AddItem(item);

        BibliographyWriteResult written = document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail });
        BibliographyItem reopened = Assert.Single(BibliographyDocument.Parse(written.Content, new BibliographyLoadOptions { Format = BibliographyFormat.CslJson }).Items);

        Assert.Equal(keyword, Assert.Single(reopened.Keywords));
    }

    [Fact]
    public void Recognized_EndNote_native_type_aliases_survive_strict_canonical_edits() {
        const string source = "<xml><records><record><rec-number>1</rec-number><ref-type name=\"article\">17</ref-type><titles><title>Before</title></titles></record></records></xml>";
        BibliographyDocument document = BibliographyDocument.Parse(source, new BibliographyLoadOptions { Format = BibliographyFormat.EndNoteXml });
        document.Items[0].Title = "After";

        BibliographyWriteResult written = document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail });
        BibliographyItem reopened = Assert.Single(BibliographyDocument.Parse(written.Content, new BibliographyLoadOptions { Format = BibliographyFormat.EndNoteXml }).Items);

        Assert.Equal(BibliographyItemType.ArticleJournal, reopened.Type);
        Assert.Equal("article", reopened.NativeType);
    }

    [Fact]
    public void Automatic_detection_honors_pre_canceled_tokens_before_format_errors() {
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();

        Assert.Throws<OperationCanceledException>(() =>
            BibliographyDocument.Parse("not bibliography", cancellationToken: cancellation.Token));
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    [Trait("Category", "ResourcePerformanceEvidence")]
#if BIBLIOGRAPHY_PERFORMANCE_EVIDENCE
    [Trait("Category", "Performance")]
#endif
    public void Tagged_value_limits_apply_before_large_line_materialization(bool continuation, bool shortContinuation) {
        _ = BibliographyDocument.Parse("TY  - JOUR\nER  -", new BibliographyLoadOptions { Format = BibliographyFormat.Ris });
        string prefix = continuation ? "TY  - JOUR\nTI  - x\n      " : "TY  - ";
#if BIBLIOGRAPHY_PERFORMANCE_EVIDENCE
        const int length = 8 * 1024 * 1024;
#else
        const int length = 128;
#endif
        string source = shortContinuation ? "TY  - BOOK\nTI  - A\n      123456\nER  -\n" : prefix + new string('x', length);
        var options = new BibliographyLoadOptions { MaxValueLength = shortContinuation ? 5 : 4 };
#if !BIBLIOGRAPHY_PERFORMANCE_EVIDENCE || NET472
        BibliographyDocument read = BibliographyDocument.Parse(source, BibliographyTestOptions.WithFormat(options, BibliographyFormat.Ris));
#else
        long before = GC.GetAllocatedBytesForCurrentThread();

        BibliographyDocument read = BibliographyDocument.Parse(source, BibliographyTestOptions.WithFormat(options, BibliographyFormat.Ris));
        long allocated = GC.GetAllocatedBytesForCurrentThread() - before;
#endif

        Assert.True(read.HasErrors);
        Assert.Contains(read.Diagnostics, diagnostic => diagnostic.Code == "BIBLIM001");
#if BIBLIOGRAPHY_PERFORMANCE_EVIDENCE && !NET472
        Assert.True(allocated < 1024 * 1024, $"Oversized tagged input allocated {allocated:N0} bytes before rejection.");
#endif
    }

    [Theory]
    [InlineData("")]
    [InlineData(" ")]
    public void Blank_EndNote_dates_remain_distinct_from_an_absent_date(string literal) {
        var document = BibliographyDocument.Create(new BibliographyCreateOptions { Format = BibliographyFormat.EndNoteXml });
        var item = new BibliographyItem { Key = "1", Type = BibliographyItemType.Book, Title = "Date" };
        item.AddDate(new BibliographyDate { Role = BibliographyDateRole.Issued, Literal = literal });
        document.AddItem(item);

        BibliographyWriteResult written = document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail });
        BibliographyDate reopened = Assert.Single(Assert.Single(BibliographyDocument.Parse(written.Content, new BibliographyLoadOptions { Format = BibliographyFormat.EndNoteXml }).Items).Dates);

        Assert.Equal(literal, reopened.Literal);
    }

    [Fact]
    public void Empty_Bib_field_names_recover_with_diagnostics() {
        const string source = "@book{x, = {value}, title={Retained}}";

        BibliographyDocument read = BibliographyDocument.Parse(source, new BibliographyLoadOptions { Format = BibliographyFormat.BibLatex });

        Assert.Contains(read.Diagnostics, diagnostic => diagnostic.Code == "BIBBIB005");
        Assert.Equal("Retained", Assert.Single(read.Items).Title);
    }
}
