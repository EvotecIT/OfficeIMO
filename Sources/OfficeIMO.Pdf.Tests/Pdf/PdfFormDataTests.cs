using OfficeIMO.Pdf;
using System.Text;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfFormDataTests {
    [Fact]
    public void XfdfRoundTripPreservesScalarAndMultiValueFields() {
        byte[] source = PdfDocument.Create()
            .TextField("Customer.Name", value: "Ada")
            .MultiSelectChoiceField("Regions", new[] { "EU", "US", "APAC" }, new[] { "EU", "APAC" })
            .ToBytes();

        string xfdf = PdfDocument.Load(source).Forms.ExportXfdf();
        PdfFormDataSet parsed = PdfFormDataSet.ParseXfdf(xfdf);

        Assert.Equal(2, parsed.Fields.Count);
        Assert.Equal(new[] { "Ada" }, Assert.Single(parsed.Fields, static field => field.Name == "Customer.Name").Values);
        Assert.Equal(new[] { "EU", "APAC" }, Assert.Single(parsed.Fields, static field => field.Name == "Regions").Values);
        Assert.Contains("http://ns.adobe.com/xfdf/", xfdf, StringComparison.Ordinal);
    }

    [Fact]
    public void ImportXfdfUsesSharedFillerAndRegeneratesReadbackValues() {
        byte[] source = PdfDocument.Create().TextField("Customer.Name", value: "Before").ToBytes();
        var data = new PdfFormDataSet(new[] { new PdfFormDataField("Customer.Name", new[] { "After" }) });

        PdfDocument updated = PdfDocument.Load(source).Edited(copy => copy.Forms.ImportXfdf(data.ToXfdf()));
        PdfFormField field = Assert.Single(updated.Reader.DocumentInfo().FormFields);

        Assert.Equal("After", field.Value);
        Assert.Single(field.Widgets);
    }

    [Fact]
    public void ParseXfdfRejectsDtdAndDuplicateNames() {
        Assert.ThrowsAny<Exception>(() => PdfFormDataSet.ParseXfdf("<!DOCTYPE xfdf [<!ENTITY x SYSTEM 'file:///tmp/x'>]><xfdf><fields><field name='A'><value>&x;</value></field></fields></xfdf>"));
        Assert.Throws<ArgumentException>(() => new PdfFormDataSet(new[] { new PdfFormDataField("A", new[] { "1" }), new PdfFormDataField("A", new[] { "2" }) }));
    }

    [Fact]
    public void XfdfByteImportHonorsDeclaredEncodingAndExportDeclaresUtf8() {
        const string value = "Zażółć";
        string xml = "<?xml version=\"1.0\" encoding=\"utf-16\"?><xfdf xmlns=\"http://ns.adobe.com/xfdf/\"><fields><field name=\"Name\"><value>" + value + "</value></field></fields></xfdf>";
        byte[] encoded = Encoding.Unicode.GetPreamble().Concat(Encoding.Unicode.GetBytes(xml)).ToArray();

        PdfFormDataSet parsed = PdfFormDataSet.ParseXfdfBytes(encoded);

        Assert.Equal(value, Assert.Single(parsed.Fields).Values[0]);
        string exported = parsed.ToXfdf();
        Assert.Contains("encoding=\"utf-8\"", exported, StringComparison.OrdinalIgnoreCase);
        Assert.Equal(value, Assert.Single(PdfFormDataSet.ParseXfdfBytes(Encoding.UTF8.GetBytes(exported)).Fields).Values[0]);
    }

    [Fact]
    public void XfdfByteImportChecksBoundBeforeXmlMaterialization() {
        byte[] oversized = new byte[17];

        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => PdfFormDataSet.ParseXfdfBytes(oversized, maxDocumentBytes: 16));
    }

    [Fact]
    public void ParseXfdfRejectsDocumentBeforeDomMaterializationAndImportExposesTheLimit() {
        const string xfdf = "<xfdf xmlns='http://ns.adobe.com/xfdf/'><fields><field name='A'><value>bounded</value></field></fields></xfdf>";

        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => PdfFormDataSet.ParseXfdf(
            xfdf,
            maxFields: 10,
            maxValueCharacters: 100,
            maxDocumentCharacters: xfdf.Length - 1));

        byte[] source = PdfDocument.Create().TextField("A", value: "before").ToBytes();
        var options = new PdfFormFillerOptions { MaxXfdfDocumentCharacters = xfdf.Length - 1 };
        Assert.Equal(nameof(PdfFormFillerOptions.MaxXfdfDocumentCharacters), Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() =>
            PdfDocument.Load(source).Forms.ImportXfdf(xfdf, options)).LimitName);
    }

    [Theory]
    [InlineData("maxFields")]
    [InlineData("maxValueCharacters")]
    [InlineData("maxDocumentCharacters")]
    [InlineData("maxDocumentBytes")]
    public void ParseXfdfLimitsNameTheParameter(string parameter) {
        const string xfdf = "<xfdf xmlns='http://ns.adobe.com/xfdf/'><fields><field name='A'><value>one</value></field>"
            + "<field name='B'><value>two</value></field></fields></xfdf>";
        int fields = parameter == "maxFields" ? 1 : 10, value = parameter == "maxValueCharacters" ? 2 : 100;
        int characters = parameter == "maxDocumentCharacters" ? 10 : 10_000, bytes = parameter == "maxDocumentBytes" ? 10 : 10_000;
        Assert.Equal(parameter, Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() =>
            PdfFormDataSet.ParseXfdfBytes(Encoding.UTF8.GetBytes(xfdf), fields, value, characters, bytes)).LimitName);
        if (parameter != "maxDocumentBytes")
            Assert.Equal(parameter, Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() =>
                PdfFormDataSet.ParseXfdf(xfdf, fields, value, characters)).LimitName);
    }

    [Theory]
    [InlineData(100, false)]
    [InlineData(300, true)]
    public void ParseXfdfLimitsTheDepthOfItsElements(int depth, bool exceeds) {
        string xfdf = "<xfdf><fields><field name='A'><value>" + string.Concat(Enumerable.Repeat("<b>", depth)) + "one" +
            string.Concat(Enumerable.Repeat("</b>", depth)) + "</value></field></fields></xfdf>";

        if (exceeds) {
            var error = Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => PdfFormDataSet.ParseXfdf(xfdf));
            Assert.Equal(("pdf", "MaxDepth"), (error.Owner, error.LimitName));
        } else {
            Assert.Equal(new[] { "A=one" }, Describe(PdfFormDataSet.ParseXfdf(xfdf)));
        }
    }

    [Fact]
    public void ParseXfdfJoinsNestedFieldNamesAndExportNestsThem() {
        const string xfdf = "<xfdf xmlns='http://ns.adobe.com/xfdf/'><fields><field name='Customer'><field name='Name'><value>Ada</value></field>"
            + "<field name='Address'><field name='City'><value>Paris</value></field></field></field></fields></xfdf>";

        PdfFormDataSet parsed = PdfFormDataSet.ParseXfdf(xfdf);

        Assert.Equal(new[] { "Customer.Name=Ada", "Customer.Address.City=Paris" }, Describe(parsed));
        Assert.Equal(Describe(parsed), Describe(PdfFormDataSet.ParseXfdf(parsed.ToXfdf())));
        Assert.Equal(2, PdfFormDataSet.ParseXfdf(xfdf, maxValueCharacters: 8).Fields.Count);
        Assert.DoesNotContain("Customer.Name", parsed.ToXfdf(), StringComparison.Ordinal);
    }

    [Fact]
    public void ParseFdfReadsNestedIndirectAndEncodedValues() {
        // The shapes other producers write: indirect kids, a parent without a value, button state names, UTF-16 text and lists.
        const string fdf = "%FDF-1.2\n1 0 obj\n<</FDF<</F(form.pdf)/Fields[<</T(Customer)/Kids[2 0 R<</T(Name)/V<FEFF0141>>>]>>"
            + "<</T(Regions)/V[(EU)(APAC)]>><</T(Note)/V(\\(a\\)\\351)>><</T(Untouched)/Ff 1>>]>>>>\nendobj\n"
            + "2 0 obj\n<</T(Agree)/V/Yes#20please>>\nendobj\ntrailer\n<</Root 1 0 R>>\n%%EOF\n";

        PdfFormDataSet parsed = PdfFormDataSet.ParseFdf(Encoding.ASCII.GetBytes(fdf));

        Assert.Equal(new[] { "Customer.Agree=Yes please", "Customer.Name=\u0141", "Regions=EU|APAC", "Note=(a)\u00E9" }, Describe(parsed));
        Assert.Equal(Describe(parsed), Describe(PdfFormDataSet.ParseFdf(parsed.ToFdf())));
        Assert.Contains("/V/Yes#20please", Encoding.ASCII.GetString(parsed.ToFdf()), StringComparison.Ordinal);
        string deepName = string.Join(".", Enumerable.Repeat("n", 100));
        Assert.Equal(new[] { deepName + "=x" }, Describe(PdfFormDataSet.ParseFdf(Data((deepName, "x")).ToFdf())));

        // The value limit counts values only, and an unused catalog before the current one does not matter.
        const string revised = "%FDF-1.2\n1 0 obj\n<</FDF<</Fields[<</T(A)/V(old)>>]>>>>\nendobj\n2 0 obj\n<</FDF<</Fields[<</T(Name)/V(B)>>]>>>>\nendobj\ntrailer\n<</Root 2 0 R>>\n%%EOF\n";
        Assert.Equal(new[] { "Name=B" }, Describe(PdfFormDataSet.ParseFdf(Encoding.ASCII.GetBytes(revised), maxValueCharacters: 1)));
        Assert.Equal("maxFields", Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => PdfFormDataSet.ParseFdf(Encoding.ASCII.GetBytes(fdf), maxFields: 2)).LimitName);
        Assert.Throws<OfficeIMO.OfficeInvalidFileException>(() => PdfFormDataSet.ParseFdf(PdfDocument.Create().TextField("A").ToBytes()));
    }

    [Fact]
    public void FdfCarriesTheValuesOfAnIndependentFormIntoAnotherCopy() {
        using PdfDocument source = PdfDocument.Load(Corpus("qpdf-form-filled-acrobat.pdf"));
        using PdfDocument target = PdfDocument.Load(Corpus("qpdf-form-from-odt.pdf"));

        // The other text box holds Greek letters, which need an embedded font to be drawn.
        byte[] fdf = new PdfFormDataSet(PdfFormDataSet.ParseFdf(source.Forms.ExportFdf()).Fields.Where(static field => field.Name != "Text Box 2")).ToFdf();
        target.Forms.ImportFdf(fdf);

        Assert.Equal(Values(source), Values(target));
        static IEnumerable<string> Values(PdfDocument document) => Describe(document.Forms.ExportData())
            .Where(static item => !item.StartsWith("Text Box 2=", StringComparison.Ordinal)).OrderBy(static item => item, StringComparer.Ordinal);
        Assert.Equal("abc potato", target.Forms.ExportData().Fields.Single(static field => field.Name == "Text Box 1").Values[0]);
    }

    [Fact]
    public void ImportSkipsAndReportsUnknownAndReadOnlyFieldsOnlyWhenAsked() {
        byte[] source = PdfDocument.Create()
            .TextField("Name", value: "Before")
            .TextField("Reference", value: "R-1", style: new PdfFormFieldStyle { IsReadOnly = true })
            .ToBytes();
        byte[] fdf = Data(("Name", "After"), ("Reference", "R-2"), ("Missing", "x")).ToFdf();
        using PdfDocument document = PdfDocument.Load(source);

        Assert.Contains("Missing", Assert.Throws<ArgumentException>(() => document.Forms.ImportFdf(fdf)).Message, StringComparison.Ordinal);
        Assert.Contains("Reference", Assert.Throws<ArgumentException>(() => document.Forms.ImportFdf(fdf,
            new PdfFormFillerOptions { SkipUnknownFields = true, ReadOnlyFields = PdfReadOnlyFieldHandling.Reject })).Message, StringComparison.Ordinal);

        var report = new PdfConversionReport();
        var options = new PdfFormFillerOptions { SkipUnknownFields = true, ReadOnlyFields = PdfReadOnlyFieldHandling.Skip }.ReportDiagnosticsTo(report);
        document.Forms.ImportFdf(fdf, options);

        Assert.Equal(new[] { "Name=After", "Reference=R-1" }, Describe(document.Forms.ExportData()));
        Assert.Equal(new[] { "form-field-read-only:Reference", "form-field-unknown:Missing" }, report.Warnings.Select(static item => item.Code + ":" + item.Source));

        // With nothing left to fill the document stays as it is.
        document.Forms.ImportData(Data(("Missing", "x")), options);
        Assert.Equal(new[] { "Name=After", "Reference=R-1" }, Describe(document.Forms.ExportData()));
    }

    [Fact]
    public void FillRecordsReportsEachRecordAndContinuesAfterAFailure() {
        using PdfDocument template = PdfDocument.Load(PdfDocument.Create()
            .TextField("Name", style: new PdfFormFieldStyle { IsRequired = true }).TextField("City", value: "Paris").ToBytes());
        int read = 0;
        IEnumerable<PdfFormDataSet> Records() {
            foreach (PdfFormDataSet record in new[] { Data(("Name", "Ada")), Data(("Nam", "typo")), Data(("City", "Rome")) }) { read++; yield return record; }
        }

        var seen = new List<string>();
        foreach (PdfFormRecordResult result in template.Forms.FillRecords(Records())) {
            using PdfDocument? document = result.Document;
            Assert.Equal(result.RecordIndex + 1, read);
            seen.Add(result.Succeeded ? string.Join(",", Describe(document!.Forms.ExportData())) : result.Error!.GetType().Name);
            Assert.Equal(result.RecordIndex == 2 ? new[] { "form-field-required-empty:Name" } : Array.Empty<string>(),
                result.Diagnostics.Select(static item => item.Code + ":" + item.Source));
        }

        Assert.Equal(new[] { "Name=Ada,City=Paris", nameof(ArgumentException), "Name=,City=Rome" }, seen);
        Assert.Equal(new[] { "Name=", "City=Paris" }, Describe(template.Forms.ExportData()));

        using PdfDocument consent = PdfDocument.Load(PdfDocument.Create().CheckBox("Agree", style: new PdfFormFieldStyle { IsRequired = true }).ToBytes());
        PdfFormRecordResult declined = Assert.Single(consent.Forms.FillRecords(new[] { Data(("Agree", "false")) }));
        declined.Document!.Dispose();
        Assert.Equal("form-field-required-empty", Assert.Single(declined.Diagnostics).Code);

        using var cancellation = new CancellationTokenSource();
        using IEnumerator<PdfFormRecordResult> canceled = template.Forms.FillRecords(Records(), cancellationToken: cancellation.Token).GetEnumerator();
        Assert.True(canceled.MoveNext());
        canceled.Current.Document!.Dispose();
        cancellation.Cancel();
        Assert.ThrowsAny<OperationCanceledException>(() => canceled.MoveNext());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void MergeRecordsKeepsEveryRecordOfAnIndependentTemplate(bool flatten) {
        using PdfDocument template = PdfDocument.Load(Corpus("qpdf-form-from-odt.pdf"));
        PdfFormDataSet[] records = { Data(("Text Box 1", "First")), Data(("Unknown", "x")), Data(("Text Box 1", "Second")) };
        var options = new PdfFormFillerOptions { Flatten = flatten };
        var failed = new List<int>();

        using PdfDocument merged = template.Forms.MergeRecords(records, options, result => { if (!result.Succeeded) failed.Add(result.RecordIndex); });

        Assert.Equal(new[] { 1 }, failed);
        PdfDocumentInfo info = merged.Inspect();
        Assert.Equal(template.Inspect().PageCount * 2, info.PageCount);
        string[] values = info.FormFields.Where(static field => field.Name!.StartsWith("Text Box 1", StringComparison.Ordinal)).Select(static field => field.Value!).ToArray();
        Assert.Equal(flatten ? Array.Empty<string>() : new[] { "First", "Second" }, values);
        Assert.Equal(new[] { 1, info.PageCount / 2 + 1 }, new[] { "First", "Second" }.Select(value => Assert.Single(merged.TextEditor.Find(value,
            new PdfTextSearchOptions { MatchCase = true, Sources = flatten ? PdfTextSearchSources.PageText : PdfTextSearchSources.FormFieldValues })).PageNumber));

        Assert.Contains("Record 1", Assert.Throws<InvalidOperationException>(() => template.Forms.MergeRecords(records, options)).Message, StringComparison.Ordinal);
    }

    [Fact]
    public void MergeRecordsStopsAtTheInputSizeLimit() {
        byte[] source = PdfDocument.Create().TextField("Name").ToBytes();
        using PdfDocument template = PdfDocument.Load(source, new PdfLoadOptions { MaxInputBytes = source.Length * 4L });

        var exception = Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() =>
            template.Forms.MergeRecords(Enumerable.Range(0, 20).Select(static index => Data(("Name", "Record " + index)))));

        Assert.Equal(nameof(PdfLoadOptions.MaxInputBytes), exception.LimitName);
    }

    private static PdfFormDataSet Data(params (string Name, string Value)[] values) =>
        new(values.Select(static item => new KeyValuePair<string, string>(item.Name, item.Value)));

    private static string[] Describe(PdfFormDataSet data) => data.Fields.Select(static field => field.Name + "=" + string.Join("|", field.Values)).ToArray();

    private static string Corpus(string name) =>
        Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Pdf", "IndependentCorpus", name);
}
