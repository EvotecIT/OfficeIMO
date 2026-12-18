namespace OfficeIMO.Bibliography.Tests;

public sealed class BibliographyCodecContractTests {
    public static TheoryData<string, BibliographyFormat> Fixtures => new TheoryData<string, BibliographyFormat> {
        { "sample.bib", BibliographyFormat.BibLatex },
        { "sample.json", BibliographyFormat.CslJson },
        { "sample.ris", BibliographyFormat.Ris },
        { "sample.nbib", BibliographyFormat.Nbib },
        { "sample.xml", BibliographyFormat.EndNoteXml }
    };

    public static TheoryData<string, BibliographyFormat, BibliographyFormat> ConversionMatrix {
        get {
            var data = new TheoryData<string, BibliographyFormat, BibliographyFormat>();
            foreach (object[] source in Fixtures) {
                foreach (BibliographyFormat destination in Enum.GetValues(typeof(BibliographyFormat))) data.Add((string)source[0], (BibliographyFormat)source[1], destination);
            }
            return data;
        }
    }

    [Theory]
    [MemberData(nameof(Fixtures))]
    public void Unchanged_fixture_is_preserved_exactly(string fileName, BibliographyFormat format) {
        byte[] source = File.ReadAllBytes(Fixture(fileName));
        BibliographyDocument read = BibliographyDocument.Load(new MemoryStream(source), new BibliographyLoadOptions { Format = format });

        BibliographyWriteResult written = read.Write();

        Assert.False(read.HasErrors);
        Assert.True(written.UsedOriginalSource);
        Assert.Equal(source, written.Bytes);
        Assert.False(written.Report.HasLoss);
    }

    [Theory]
    [MemberData(nameof(Fixtures))]
    public void Edited_canonical_output_is_deterministic_and_reopens(string fileName, BibliographyFormat format) {
        BibliographyDocument document = BibliographyDocument.Load(Fixture(fileName), new BibliographyLoadOptions { Format = format });
        Assert.Single(document.Items);
        document.Items[0].Title = "Edited citation title";
        var options = new BibliographySaveOptions { Format = format, Mode = BibliographyWriterMode.Canonical, NewLine = "\n", LossPolicy = OfficeLossPolicy.Fail };

        BibliographyWriteResult first = document.Write(options);
        BibliographyWriteResult second = document.Write(options);
        BibliographyDocument reopened = BibliographyDocument.Parse(first.Content, new BibliographyLoadOptions { Format = format });

        Assert.False(first.Report.HasLoss);
        Assert.False(first.UsedOriginalSource);
        Assert.Equal(first.Bytes, second.Bytes);
        Assert.False(reopened.HasErrors);
        Assert.Equal("Edited citation title", Assert.Single(reopened.Items).Title);
        Assert.Contains("retained", first.Content, StringComparison.OrdinalIgnoreCase);
    }


    [Theory]
    [InlineData(BibliographyFormat.BibTex)]
    [InlineData(BibliographyFormat.BibLatex)]
    [InlineData(BibliographyFormat.CslJson)]
    [InlineData(BibliographyFormat.Ris)]
    [InlineData(BibliographyFormat.Nbib)]
    [InlineData(BibliographyFormat.EndNoteXml)]
    public void New_document_writes_and_reopens_in_every_format(BibliographyFormat format) {
        BibliographyDocument document = CreateDocument();

        BibliographyWriteResult written = document.Write(new BibliographySaveOptions { Format = format, Mode = BibliographyWriterMode.Canonical });
        BibliographyDocument reopened = BibliographyDocument.Parse(written.Content, new BibliographyLoadOptions { Format = format });

        Assert.False(reopened.HasErrors);
        BibliographyItem item = Assert.Single(reopened.Items);
        Assert.Equal("smith2025", item.Key);
        Assert.Equal("Interoperable Bibliographies", item.Title);
        Assert.NotNull(item.GetDate(BibliographyDateRole.Issued));
    }

    [Theory]
    [MemberData(nameof(ConversionMatrix))]
    public void Every_source_format_converts_deterministically_and_reopens(string fileName, BibliographyFormat sourceFormat, BibliographyFormat destinationFormat) {
        BibliographyDocument source = BibliographyDocument.Load(Fixture(fileName), new BibliographyLoadOptions { Format = sourceFormat });
        var options = new BibliographySaveOptions { Format = destinationFormat, Mode = BibliographyWriterMode.Canonical };

        BibliographyWriteResult first = source.Write(options);
        BibliographyWriteResult second = source.Write(options);
        BibliographyDocument reopened = BibliographyDocument.Parse(first.Content, new BibliographyLoadOptions { Format = destinationFormat });

        Assert.Equal(first.Bytes, second.Bytes);
        Assert.False(reopened.HasErrors);
        Assert.Equal(source.Items[0].Title, Assert.Single(reopened.Items).Title);
        bool sameBibFamily = (sourceFormat == BibliographyFormat.BibTex || sourceFormat == BibliographyFormat.BibLatex) && (destinationFormat == BibliographyFormat.BibTex || destinationFormat == BibliographyFormat.BibLatex);
        if (sourceFormat != destinationFormat && !sameBibFamily) Assert.True(first.Report.HasLoss);
    }

    [Fact]
    public void Strict_conversion_rejects_unrepresentable_data() {
        BibliographyDocument document = CreateDocument();
        document.Items[0].AddDate(new BibliographyDate { Role = BibliographyDateRole.Submitted, Year = 2023 });
        document.Items[0].AddNativeField(new BibliographyNativeField(BibliographyFormat.CslJson, "x-private", "value", "{\"nested\":true}"));

        BibliographyConversionLossException exception = Assert.Throws<BibliographyConversionLossException>(() => document.Write(new BibliographySaveOptions {
            Format = BibliographyFormat.Ris,
            Mode = BibliographyWriterMode.Canonical,
            LossPolicy = OfficeLossPolicy.Fail
        }));

        Assert.True(exception.Report.HasLoss);
        Assert.Contains(exception.Report.NativeDiagnostics, diagnostic => diagnostic.Action == BibliographyConversionAction.Omitted && diagnostic.Field == "dates.Submitted");
        Assert.Contains(exception.Report.NativeDiagnostics, diagnostic => diagnostic.Field == "x-private");
    }

    [Fact]
    public void Bib_parser_handles_nested_braces_concatenation_and_string_macros() {
        const string source = "@string{j = {Journal}}\n@article{k,title={A {Nested} Title},journal=j # { Letters},author={Doe, Jane and {Example Group}},year=2024}";

        BibliographyDocument read = BibliographyDocument.Parse(source, new BibliographyLoadOptions { Format = BibliographyFormat.BibLatex });
        BibliographyItem item = Assert.Single(read.Items);

        Assert.Equal("A {Nested} Title", item.Title);
        Assert.Equal("Journal Letters", item.ContainerTitle);
        Assert.Equal(2, item.Contributors.Count);
        Assert.Equal(2024, item.GetDate(BibliographyDateRole.Issued)?.Year);
    }

    [Fact]
    public void Csl_unknown_json_value_survives_canonical_same_format_write() {
        BibliographyDocument document = BibliographyDocument.Parse("[{\"id\":\"x\",\"type\":\"book\",\"author\":[{\"literal\":\"Team\",\"ORCID\":\"id\"}],\"issued\":{\"date-parts\":[[2025]],\"circa\":true},\"x-data\":{\"a\":[1,true]}}]", new BibliographyLoadOptions { Format = BibliographyFormat.CslJson });
        document.Items[0].Title = "Changed";

        string output = document.Write(new BibliographySaveOptions { Format = BibliographyFormat.CslJson, Mode = BibliographyWriterMode.Canonical }).Content;

        using System.Text.Json.JsonDocument json = System.Text.Json.JsonDocument.Parse(output);
        System.Text.Json.JsonElement root = json.RootElement[0];
        System.Text.Json.JsonElement data = root.GetProperty("x-data");
        Assert.Equal(System.Text.Json.JsonValueKind.Object, data.ValueKind);
        System.Text.Json.JsonElement values = data.GetProperty("a");
        Assert.Equal(System.Text.Json.JsonValueKind.Array, values.ValueKind);
        Assert.Equal(2, values.GetArrayLength());
        Assert.Equal(1, values[0].GetInt32());
        Assert.True(values[1].GetBoolean());
        Assert.Equal("id", root.GetProperty("author")[0].GetProperty("ORCID").GetString());
        Assert.True(root.GetProperty("issued").GetProperty("circa").GetBoolean());
    }

    [Theory]
    [InlineData("@custom{x,title={Custom}}", BibliographyFormat.BibLatex, "custom")]
    [InlineData("[{\"id\":\"x\",\"type\":\"custom-type\",\"title\":\"Custom\"}]", BibliographyFormat.CslJson, "custom-type")]
    [InlineData("TY  - CUST\nID  - x\nTI  - Custom\nER  -\n", BibliographyFormat.Ris, "CUST")]
    [InlineData(null, BibliographyFormat.Ris, "CUSTOM")]
    public void Safe_custom_types_survive_strict_same_format_writes(string? source, BibliographyFormat format, string expectedType) {
        BibliographyDocument document;
        if (source is null) {
            document = BibliographyDocument.Create(new BibliographyCreateOptions { Format = format });
            document.AddItem(new BibliographyItem { Key = "x", Type = BibliographyItemType.Unknown, NativeType = expectedType, Title = "Type" });
        } else {
            document = BibliographyDocument.Parse(source, new BibliographyLoadOptions { Format = format });
            document.Items[0].Title = "Changed";
        }

        BibliographyWriteResult result = document.Write(new BibliographySaveOptions { Format = format, Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail });
        BibliographyItem reopened = BibliographyDocument.Parse(result.Content, new BibliographyLoadOptions { Format = format }).Items[0];

        Assert.Equal(BibliographyItemType.Unknown, reopened.Type);
        Assert.Equal(expectedType, reopened.NativeType);
    }

    [Fact]
    public void Csl_date_range_survives_strict_canonical_edit() {
        BibliographyDocument document = BibliographyDocument.Parse("[{\"id\":\"range\",\"type\":\"book\",\"issued\":{\"date-parts\":[[2024,1,2],[2025,3,4]]}}]", new BibliographyLoadOptions { Format = BibliographyFormat.CslJson });
        document.Items[0].Title = "Edited range";

        BibliographyWriteResult written = document.Write(new BibliographySaveOptions { Format = BibliographyFormat.CslJson, Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail });
        BibliographyDate date = Assert.Single(BibliographyDocument.Parse(written.Content, new BibliographyLoadOptions { Format = BibliographyFormat.CslJson }).Items[0].Dates);

        Assert.Equal(2024, date.Year); Assert.Equal(1, date.Month); Assert.Equal(2, date.Day);
        Assert.Equal(2025, date.EndYear); Assert.Equal(3, date.EndMonth); Assert.Equal(4, date.EndDay);
    }

    [Fact]
    public void Date_range_reports_loss_for_destination_without_exact_range_contract() {
        BibliographyDocument document = BibliographyDocument.Parse("[{\"id\":\"range\",\"type\":\"book\",\"issued\":{\"date-parts\":[[2024],[2025]]}}]", new BibliographyLoadOptions { Format = BibliographyFormat.CslJson });

        BibliographyConversionLossException exception = Assert.Throws<BibliographyConversionLossException>(() => document.Write(new BibliographySaveOptions { Format = BibliographyFormat.BibTex, Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail }));

        Assert.Contains(exception.Report.Diagnostics, diagnostic => diagnostic.Code == "BIBCONV219");
    }

    [Theory]
    [InlineData(BibliographyFormat.BibTex)]
    [InlineData(BibliographyFormat.BibLatex)]
    [InlineData(BibliographyFormat.CslJson)]
    [InlineData(BibliographyFormat.Ris)]
    [InlineData(BibliographyFormat.Nbib)]
    [InlineData(BibliographyFormat.EndNoteXml)]
    public void Missing_keys_receive_unique_deterministic_fallbacks(BibliographyFormat format) {
        var document = BibliographyDocument.Create(new BibliographyCreateOptions { Format = format });
        document.AddItem(new BibliographyItem { Type = BibliographyItemType.Book, Title = "First" });
        document.AddItem(new BibliographyItem { Type = BibliographyItemType.Book, Title = "Second" });

        BibliographyWriteResult first = document.Write(new BibliographySaveOptions { Format = format, Mode = BibliographyWriterMode.Canonical });
        BibliographyWriteResult second = document.Write(new BibliographySaveOptions { Format = format, Mode = BibliographyWriterMode.Canonical });
        string[] keys = BibliographyDocument.Parse(first.Content, new BibliographyLoadOptions { Format = format }).Items.Select(static item => item.Key).ToArray();

        Assert.Equal(first.Bytes, second.Bytes);
        Assert.Equal(new[] { "item-1", "item-2" }, keys);
        Assert.Contains(first.Report.Diagnostics, diagnostic => diagnostic.Code == "BIBCONV215");
    }

    [Fact]
    public void Strict_write_rejects_duplicate_keys() {
        var document = BibliographyDocument.Create(new BibliographyCreateOptions { Format = BibliographyFormat.CslJson });
        document.AddItem(new BibliographyItem { Key = "duplicate", Type = BibliographyItemType.Book, Title = "First" });
        document.AddItem(new BibliographyItem { Key = "duplicate", Type = BibliographyItemType.Book, Title = "Second" });

        BibliographyConversionLossException exception = Assert.Throws<BibliographyConversionLossException>(() => document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail }));

        Assert.Equal(2, exception.Report.Diagnostics.Count(diagnostic => diagnostic.Code == "BIBCONV216"));
    }

    [Fact]
    public void Nbib_unknown_safe_tag_survives_strict_same_format_edit() {
        BibliographyDocument document = BibliographyDocument.Parse("PMID- 1\nPT  - Randomized Controlled Trial\nTI  - Original\n", new BibliographyLoadOptions { Format = BibliographyFormat.Nbib });
        document.Items[0].Title = "Edited";

        BibliographyWriteResult written = document.Write(new BibliographySaveOptions { Format = BibliographyFormat.Nbib, Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail });
        BibliographyItem reopened = Assert.Single(BibliographyDocument.Parse(written.Content, new BibliographyLoadOptions { Format = BibliographyFormat.Nbib }).Items);

        Assert.Contains(reopened.NativeFields, field => field.Name == "PT" && field.Value == "Randomized Controlled Trial");
    }

    private static BibliographyDocument CreateDocument() {
        var document = BibliographyDocument.Create(new BibliographyCreateOptions { Format = BibliographyFormat.CslJson });
        var item = new BibliographyItem {
            Key = "smith2025", Type = BibliographyItemType.ArticleJournal, Title = "Interoperable Bibliographies", ContainerTitle = "Journal of Formats",
            Publisher = "Example Press", PublisherPlace = "Warsaw", Volume = "12", Issue = "3", Pages = "10-20", Abstract = "A format-neutral test.", Language = "en", Url = "https://example.test/item"
        };
        item.AddContributor(new BibliographyContributor(BibliographyContributorRole.Author, new BibliographyName { Given = "Alex", Family = "Smith" }));
        item.AddDate(new BibliographyDate { Role = BibliographyDateRole.Issued, Year = 2025, Month = 6, Day = 2 });
        item.AddIdentifier(new BibliographyIdentifier("DOI", "10.1000/test")); item.Keywords = item.Keywords.Append("bibliography").ToArray(); item.Notes = item.Notes.Append("Verified fixture").ToArray(); document.AddItem(item);
        return document;
    }

    private static string Fixture(string name) => Path.Combine(AppContext.BaseDirectory, "Fixtures", name);
}
