using System.Text.Json;

namespace OfficeIMO.Bibliography.Tests;

public sealed class BibliographyReviewRemediationTests {
    [Theory]
    [InlineData(BibliographyFormat.Ris, "malformed", "\n", 2)]
    [InlineData(BibliographyFormat.BibTex, "outside@?", "", 3)]
    public void Parsers_stop_after_the_configured_diagnostic_limit(BibliographyFormat format, string fragment, string separator, int limit) {
        string source = string.Join(separator, Enumerable.Repeat(fragment, 100));

        BibliographyTestOptions.AssertLimit(nameof(BibliographyLoadOptions.MaxDiagnosticCount), () =>
            BibliographyDocument.Parse(source, new BibliographyLoadOptions { MaxDiagnosticCount = limit, Format = format }));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Edited_raw_backed_CSL_fields_report_shape_flattening_and_use_public_values(bool includeNameAndDateOwners) {
        string source = includeNameAndDateOwners
            ? "[{\"id\":\"x\",\"type\":\"book\",\"x-item\":{\"enabled\":true},\"author\":[{\"literal\":\"Team\",\"x-name\":{\"rank\":1}}],\"issued\":{\"literal\":\"soon\",\"x-date\":{\"certainty\":\"low\"}}}]"
            : "[{\"id\":\"x\",\"type\":\"book\",\"custom\":{\"old\":true}}]";
        string itemField = includeNameAndDateOwners ? "x-item" : "custom";
        string itemValue = includeNameAndDateOwners ? "item-edited" : "flattened";
        BibliographyDocument document = BibliographyDocument.Parse(source, new BibliographyLoadOptions { Format = BibliographyFormat.CslJson });
        BibliographyItem item = document.Items[0];
        item.NativeFields[0].Value = itemValue;
        if (includeNameAndDateOwners) {
            item.Contributors[0].Name.NativeFields[0].Value = "name-edited";
            item.Dates[0].NativeFields[0].Value = "date-edited";
        }

        BibliographyWriteResult written = document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical });
        BibliographyConversionLossException strict = Assert.Throws<BibliographyConversionLossException>(() =>
            document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail }));

        using JsonDocument json = JsonDocument.Parse(written.Content);
        JsonElement root = json.RootElement[0];
        Assert.Equal(itemValue, root.GetProperty(itemField).GetString());
        Assert.Contains(written.Report.NativeDiagnostics, diagnostic => diagnostic.Code == "BIBCONV126" && diagnostic.Field == itemField);
        Assert.Contains(strict.Report.NativeDiagnostics, diagnostic => diagnostic.Code == "BIBCONV126" && diagnostic.Field == itemField);
        if (includeNameAndDateOwners) {
            Assert.Equal("name-edited", root.GetProperty("author")[0].GetProperty("x-name").GetString());
            Assert.Equal("date-edited", root.GetProperty("issued").GetProperty("x-date").GetString());
            Assert.Contains(written.Report.NativeDiagnostics, diagnostic => diagnostic.Code == "BIBCONV127" && diagnostic.Field == "author.x-name");
            Assert.Contains(written.Report.NativeDiagnostics, diagnostic => diagnostic.Code == "BIBCONV128" && diagnostic.Field == "issued.x-date");
            Assert.Contains(strict.Report.NativeDiagnostics, diagnostic => diagnostic.Code == "BIBCONV127" && diagnostic.Field == "author.x-name");
            Assert.Contains(strict.Report.NativeDiagnostics, diagnostic => diagnostic.Code == "BIBCONV128" && diagnostic.Field == "issued.x-date");
        }
    }

    [Fact]
    public void Bib_writer_omits_unsafe_and_typed_field_identifier_schemes() {
        var document = BibliographyDocument.Create(new BibliographyCreateOptions { Format = BibliographyFormat.BibLatex });
        var item = new BibliographyItem { Key = "x", Type = BibliographyItemType.Book, Title = "Safe output" };
        item.AddIdentifier(new BibliographyIdentifier("custom id", "unsafe"));
        item.AddIdentifier(new BibliographyIdentifier("title", "collision"));
        document.AddItem(item);

        BibliographyWriteResult written = document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical });
        BibliographyConversionLossException strict = Assert.Throws<BibliographyConversionLossException>(() => document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail }));

        Assert.False(BibliographyDocument.Parse(written.Content, new BibliographyLoadOptions { Format = BibliographyFormat.BibLatex }).HasErrors);
        Assert.DoesNotContain("custom id", written.Content, StringComparison.OrdinalIgnoreCase);
        Assert.Equal(2, strict.Report.Diagnostics.Count(diagnostic => diagnostic.Code == "BIBCONV129"));
    }

    [Theory]
    [InlineData("<xml><records><record><rec-number>1</rec-number><ref-type name=\"Book\">6</ref-type><titles><title>abc<empty />def</title></titles></record></records></xml>", 5)]
    [InlineData("<xml><records><record><rec-number>1</rec-number><ref-type name=\"Oversized\">6</ref-type></record></records></xml>", 5)]
    [InlineData("<xml><!--long--><records/></xml>", 3)]
    [InlineData("<xml><?review long?><records/></xml>", 3)]
    [InlineData("<records>oversized<record><rec-number>1</rec-number><ref-type name=\"Book\">6</ref-type><titles><title>Before</title></titles></record></records>", 4)]
    [InlineData("<records><record>oversized<rec-number>1</rec-number><ref-type name=\"Book\">6</ref-type><titles><title>Before</title></titles></record></records>", 4)]
    [InlineData("<xml><extension><x/><x/><x/><x/><x/><x/><x/><x/><x/><x/><x/><x/><x/><x/><x/><x/><x/><x/><x/><x/><x/><x/><x/><x/><x/><x/><x/><x/><x/><x/></extension><records/></xml>", 80)]
    [InlineData("<xml xmlns:ext=\"urn:extension\"><records><record><rec-number>1</rec-number><ext:data><x/><x/><x/><x/><x/><x/><x/><x/><x/><x/><x/><x/><x/><x/><x/><x/><x/><x/><x/><x/><x/><x/><x/><x/><x/><x/><x/><x/><x/><x/></ext:data></record></records></xml>", 80)]
    public void EndNote_XML_values_observe_the_value_length_limit(string source, int limit) {
        BibliographyTestOptions.AssertLimit(nameof(BibliographyLoadOptions.MaxValueLength), () => BibliographyDocument.Parse(source, new BibliographyLoadOptions { MaxValueLength = limit, Format = BibliographyFormat.EndNoteXml }));
    }


    [Fact]
    public void EndNote_limits_report_character_offsets() {
        const string source = "<xml>\r\n  <records>\r\n    <record>\r\n      <rec-number>1</rec-number>\r\n      <ref-type name=\"Book\">6</ref-type>\r\n      <titles><title>abcdef</title></titles>\r\n    </record>\r\n  </records>\r\n</xml>";

        BibliographyTestOptions.AssertLimit(nameof(BibliographyLoadOptions.MaxValueLength), () =>
            BibliographyDocument.Parse(source, new BibliographyLoadOptions { MaxValueLength = 5, Format = BibliographyFormat.EndNoteXml }),
            source.IndexOf("<title>", StringComparison.Ordinal));
    }

    [Fact]
    public void Bib_native_entries_observe_the_value_count_limit() {
        const string source = "@comment{a}\n@comment{b}\n@comment{c}";

        BibliographyTestOptions.AssertLimit(nameof(BibliographyLoadOptions.MaxValueCount), () => BibliographyDocument.Parse(source, new BibliographyLoadOptions { MaxValueCount = 2, Format = BibliographyFormat.BibLatex }));
    }

    [Fact]
    public void Bib_keyword_items_observe_the_value_count_limit() {
        const string source = "@book{x,keywords={alpha,beta,gamma}}";

        BibliographyTestOptions.AssertLimit(nameof(BibliographyLoadOptions.MaxValueCount), () => BibliographyDocument.Parse(source, new BibliographyLoadOptions { MaxValueCount = 4, Format = BibliographyFormat.BibLatex }));
    }

    [Fact]
    public void Strict_canonical_write_rejects_partially_recovered_source() {
        BibliographyDocument document = BibliographyDocument.Parse("@book{a,title={A}}\n@book", new BibliographyLoadOptions { Format = BibliographyFormat.BibLatex });

        BibliographyConversionLossException exception = Assert.Throws<BibliographyConversionLossException>(() => document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail }));

        Assert.Contains(exception.Report.Diagnostics, diagnostic => diagnostic.Code == "BIBCONV222");
    }

    [Theory]
    [InlineData("ignored\n@book{x,title={A}}", BibliographyFormat.BibLatex)]
    [InlineData("malformed\nTY  - BOOK\nID  - x\nER  -\n", BibliographyFormat.Ris)]
    [InlineData("[1,{\"id\":\"x\",\"type\":\"book\"}]", BibliographyFormat.CslJson)]
    public void Strict_canonical_write_rejects_ignored_source_fragments(string source, BibliographyFormat format) {
        BibliographyDocument document = BibliographyDocument.Parse(source, new BibliographyLoadOptions { Format = format });

        BibliographyConversionLossException exception = Assert.Throws<BibliographyConversionLossException>(() => document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail }));

        Assert.Contains(exception.Report.Diagnostics, diagnostic => diagnostic.Code == "BIBCONV222");
    }

    [Fact]
    public void Bib_literal_contributor_with_and_reopens_as_one_name() {
        var document = BibliographyDocument.Create(new BibliographyCreateOptions { Format = BibliographyFormat.BibLatex });
        var item = new BibliographyItem { Key = "x", Type = BibliographyItemType.Book, Title = "Corporate author" };
        item.AddContributor(new BibliographyContributor(BibliographyContributorRole.Author, new BibliographyName { Literal = "Research and Development Team" }));
        document.AddItem(item);

        BibliographyWriteResult written = document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail });
        BibliographyContributor contributor = Assert.Single(BibliographyDocument.Parse(written.Content, new BibliographyLoadOptions { Format = BibliographyFormat.BibLatex }).Items[0].Contributors);

        Assert.Contains("{{Research and Development Team}}", written.Content, StringComparison.Ordinal);
        Assert.Equal("Research and Development Team", contributor.Name.Literal);
    }

    [Fact]
    public void Csl_keyword_delimiters_survive_strict_canonical_round_trip() {
        BibliographyDocument document = BibliographyDocument.Parse("[{\"id\":\"x\",\"type\":\"book\",\"keyword\":\"alpha, beta; gamma\"}]", new BibliographyLoadOptions { Format = BibliographyFormat.CslJson });

        BibliographyWriteResult written = document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail });
        BibliographyItem reopened = Assert.Single(BibliographyDocument.Parse(written.Content, new BibliographyLoadOptions { Format = BibliographyFormat.CslJson }).Items);

        Assert.Equal("alpha, beta; gamma", Assert.Single(reopened.Keywords));
    }

    [Fact]
    public void Empty_CSL_contributor_objects_count_toward_the_value_limit() {
        const string source = "[{\"id\":\"x\",\"type\":\"book\",\"author\":[{},{},{}]}]";

        BibliographyTestOptions.AssertLimit(nameof(BibliographyLoadOptions.MaxValueCount), () => BibliographyDocument.Parse(source, new BibliographyLoadOptions { MaxValueCount = 4, Format = BibliographyFormat.CslJson }));
    }


    [Fact]
    public void Edited_structured_EndNote_field_reports_flattened_child_markup() {
        const string source = "<xml><records><record><rec-number>1</rec-number><ref-type name=\"Book\">6</ref-type><custom><nested>original</nested></custom></record></records></xml>";
        BibliographyDocument document = BibliographyDocument.Parse(source, new BibliographyLoadOptions { Format = BibliographyFormat.EndNoteXml });
        document.Items[0].NativeFields.Single(field => field.Name == "custom").Value = "edited";

        BibliographyWriteResult written = document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical });
        BibliographyConversionLossException strict = Assert.Throws<BibliographyConversionLossException>(() =>
            document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail }));
        BibliographyNativeField reopened = BibliographyDocument.Parse(written.Content, new BibliographyLoadOptions { Format = BibliographyFormat.EndNoteXml }).Items[0].NativeFields.Single(field => field.Name == "custom");

        Assert.Equal("edited", reopened.Value);
        Assert.Contains("<custom>edited</custom>", written.Content, StringComparison.Ordinal);
        Assert.Contains(strict.Report.NativeDiagnostics, diagnostic => diagnostic.Code == "BIBCONV234" && diagnostic.Field == "native.custom");
    }

    [Theory]
    [InlineData("TY  - BOOK\r\nTI  - abcde\r\nER  -\r\n", BibliographyFormat.Ris, "TI")]
    [InlineData("PMID- 1\r\nTI  - abcde\r\n", BibliographyFormat.Nbib, "TI")]
    public void Tagged_limits_report_character_offsets(string source, BibliographyFormat format, string failingTag) {
        BibliographyTestOptions.AssertLimit(nameof(BibliographyLoadOptions.MaxValueLength), () =>
            BibliographyDocument.Parse(source, new BibliographyLoadOptions { MaxValueLength = 4, Format = format }),
            source.IndexOf(failingTag, StringComparison.Ordinal));
    }

    [Fact]
    public void CSL_writer_rejects_native_values_that_require_nondefault_read_depth() {
        string nested = new string('[', 1010) + "0" + new string(']', 1010);
        string source = "[{\"id\":\"x\",\"type\":\"book\",\"custom\":" + nested + "}]";
        var readOptions = new BibliographyLoadOptions { MaxNestingDepth = 1024 };
        BibliographyDocument document = BibliographyDocument.Parse(source, BibliographyTestOptions.WithFormat(readOptions, BibliographyFormat.CslJson));

        BibliographyConversionLossException exception = Assert.Throws<BibliographyConversionLossException>(() =>
            document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail }));
        BibliographyWriteResult written = document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical });
        BibliographyDocument reopened = BibliographyDocument.Parse(written.Content, new BibliographyLoadOptions { Format = BibliographyFormat.CslJson });

        Assert.False(reopened.HasErrors);
        Assert.Contains(exception.Report.Diagnostics, diagnostic => diagnostic.Code == "BIBCONV247" || diagnostic.Code == "BIBCONV126");
        Assert.Contains(written.Report.NativeDiagnostics, diagnostic => diagnostic.Code == "BIBCONV126" && diagnostic.Field == "custom");
    }

    [Fact]
    public void CSL_parser_observes_cancellation_while_materializing_an_empty_root() {
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();

        Assert.Throws<OperationCanceledException>(() =>
            CslJsonCodec.Parse("[]", new BibliographyLoadOptions(), new System.Collections.Generic.List<BibliographyDiagnostic>(), out _, cancellation.Token));
    }
}
