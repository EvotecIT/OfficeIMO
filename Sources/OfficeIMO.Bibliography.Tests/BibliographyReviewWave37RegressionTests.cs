namespace OfficeIMO.Bibliography.Tests;

public sealed class BibliographyReviewWave37RegressionTests {
    [Theory]
    [InlineData("% first\r% second\r@book{x,title={Title}}", BibliographyFormat.BibLatex)]
    [InlineData("// first\r// second\r[{\"id\":\"x\",\"type\":\"book\"}]", BibliographyFormat.CslJson)]
    [InlineData("% first\r\n@book{x,title={Title}}", BibliographyFormat.BibLatex)]
    [InlineData("// first\r\n[{\"id\":\"x\",\"type\":\"book\"}]", BibliographyFormat.CslJson)]
    public void Detection_accepts_line_comments_with_CR_or_CRLF_endings(string source, BibliographyFormat expected) {
        Assert.Equal(expected, BibliographyDocument.Parse(source).SourceFormat);
    }

    [Fact]
    public void Canonical_CR_only_Bib_output_with_a_leading_comment_is_auto_detectable() {
        BibliographyDocument document = BibliographyDocument.Parse("% retained\n@book{x,title={Before}}", new BibliographyLoadOptions { Format = BibliographyFormat.BibLatex });
        document.Items[0].Title = "After";

        BibliographyWriteResult written = document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical, NewLine = "\r" });
        BibliographyDocument reopened = BibliographyDocument.Parse(written.Content);

        Assert.Equal(BibliographyFormat.BibLatex, reopened.SourceFormat);
        Assert.Equal("After", Assert.Single(reopened.Items).Title);
    }

    [Theory]
    [InlineData("[\n{\"title\":\"Ł\",?}]", 2, 2, "?")]
    [InlineData("[\r\n{\"title\":\"Ł\",?}]", 2, 3, "?")]
    [InlineData("[\r{\"title\":\"Ł\",?}]", 2, 2, "?")]
    [InlineData("[{\"id\":\"😀\" \"type\":\"book\"}]", 1, 0, "\"type\"")]
    public void CSL_syntax_diagnostics_map_all_supported_line_endings(string source, int expectedLine, int lineStart, string offendingToken) {
        int expectedOffset = source.IndexOf(offendingToken, StringComparison.Ordinal);

        BibliographyDiagnostic diagnostic = Assert.Single(BibliographyDocument.Parse(source, new BibliographyLoadOptions { Format = BibliographyFormat.CslJson }).Diagnostics);

        Assert.Equal("BIBCSL002", diagnostic.Code);
        Assert.Equal(expectedOffset, diagnostic.Offset);
        Assert.Equal(expectedLine, diagnostic.Line);
        Assert.Equal(expectedOffset - lineStart + 1, diagnostic.Column);
    }

    [Theory]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void Undefined_writer_enums_are_rejected_before_preserve_or_normalization(bool invalidFormat, bool sourceBacked) {
        BibliographyDocument document = sourceBacked
            ? BibliographyDocument.Parse("@book{x,title={Exact}}", new BibliographyLoadOptions { Format = BibliographyFormat.BibLatex })
            : BibliographyDocument.Create(new BibliographyCreateOptions { Format = BibliographyFormat.BibLatex });
        var options = invalidFormat
            ? new BibliographySaveOptions { Format = (BibliographyFormat)99 }
            : new BibliographySaveOptions { Mode = (BibliographyWriterMode)99 };

        ArgumentOutOfRangeException exception = Assert.Throws<ArgumentOutOfRangeException>(() => document.Write(options));

        Assert.Equal(invalidFormat ? nameof(BibliographySaveOptions.Format) : nameof(BibliographySaveOptions.Mode), exception.ParamName);
    }


    [Theory]
    [InlineData("[999999999999999999999]")]
    [InlineData("[2024,0]")]
    [InlineData("[2024,13]")]
    [InlineData("[2024,1,0]")]
    [InlineData("[2024,1,32]")]
    [InlineData("[2024,1,1],[2025,13,1]")]
    [InlineData("[2024,1,1],[2025,1,32]")]
    public void Out_of_range_CSL_date_parts_remain_native_and_reopen_exactly(string dateParts) {
        string source = "[{\"id\":\"x\",\"type\":\"book\",\"issued\":{\"date-parts\":[" + dateParts + "]}}]";
        BibliographyDocument read = BibliographyDocument.Parse(source, new BibliographyLoadOptions { Format = BibliographyFormat.CslJson });
        BibliographyDate date = Assert.Single(read.Items[0].Dates);
        read.Items[0].Title = "Edited";

        BibliographyWriteResult written = read.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail });
        BibliographyDocument reread = BibliographyDocument.Parse(written.Content, new BibliographyLoadOptions { Format = BibliographyFormat.CslJson });
        BibliographyDate reopened = Assert.Single(reread.Items[0].Dates);

        Assert.False(read.HasErrors);
        Assert.False(reread.HasErrors);

        Assert.Null(date.Month);
        Assert.Null(date.Day);
        Assert.Contains(date.NativeFields, field => field.Name == "date-parts");
        Assert.Contains(read.Diagnostics, diagnostic => diagnostic.Code == "BIBCSL005");
        Assert.Contains(reopened.NativeFields, field => field.Name == "date-parts" && RemoveWhitespace(field.Value).Contains(dateParts, StringComparison.Ordinal));
    }

    private static string RemoveWhitespace(string value) => new string(value.Where(static character => !char.IsWhiteSpace(character)).ToArray());
}
