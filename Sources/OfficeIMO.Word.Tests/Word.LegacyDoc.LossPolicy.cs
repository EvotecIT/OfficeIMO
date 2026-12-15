using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using OfficeIMO.Word.LegacyDoc;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    private const string DocOmittedContentCode = "word-doc-write-omitted";

    // Three kinds of content a binary DOC can't hold, between text it can.
    private WordDocument CreateDocumentWithContentDocCannotHold() {
        WordDocument document = WordDocument.Create();
        document.AddParagraph("Kept before");
        document.AddParagraph("Floating picture")
            .AddImage(Path.Combine(_directoryWithImages, "Kulek.jpg"), OfficeIMO.OfficeLength.Pixels(50), OfficeIMO.OfficeLength.Pixels(50),
                options: new WordImageOptions { Wrapping = WordImageTextWrapping.Square });
        WordParagraph scaled = document.AddParagraph("Scaled text");
        scaled.EditRun(run => {
            run.RunProperties ??= new RunProperties();
            run.RunProperties.AddChild(new CharacterScale { Val = 0 }, true);
        });
        document.AddParagraph("Highlighted text").EditRun(run => {
            run.RunProperties ??= new RunProperties();
            run.RunProperties.AddChild(new Underline { Val = UnderlineValues.None }, true);
            run.RunProperties.AddChild(new TextEffect { Val = TextEffectValues.Shimmer }, true);
        });
        document.AddParagraph("Kept after");
        return document;
    }

    [Fact]
    public void LegacyDoc_DefaultPolicyRefusesAndListsEveryFinding() {
        using WordDocument document = CreateDocumentWithContentDocCannotHold();
        byte[] untouched = { 1, 2, 3 };
        using var destination = new MemoryStream();
        destination.Write(untouched, 0, untouched.Length);

        OfficeConversionException refusal = Assert.Throws<OfficeConversionException>(() =>
            document.Save(destination, new WordSaveOptions { Format = WordFileFormat.Doc }));

        OfficeDiagnostic[] findings = refusal.Report.Diagnostics.Where(finding => finding.Code == DocOmittedContentCode).ToArray();
        Assert.Equal(3, findings.Length);
        Assert.Contains(findings, finding => finding.Message.Contains("inline pictures", StringComparison.OrdinalIgnoreCase));
        Assert.Contains(findings, finding => finding.Message.Contains("1 through 600", StringComparison.Ordinal));
        Assert.Contains(findings, finding => finding.Message.Contains("effect", StringComparison.OrdinalIgnoreCase));
        Assert.All(findings, finding => Assert.Equal(OfficeConversionLossKind.Omission, finding.LossKind));
        Assert.Equal(untouched, destination.ToArray());
    }

    [Fact]
    public void LegacyDoc_ReportPolicyWritesAFileThatOpensAgainAndListsEachLossOnce() {
        using WordDocument document = CreateDocumentWithContentDocCannotHold();
        using var destination = new MemoryStream();

        OfficeConversionReport report = document.Save(destination,
            new WordSaveOptions { Format = WordFileFormat.Doc, LossPolicy = OfficeLossPolicy.Report });

        OfficeDiagnostic[] findings = report.Diagnostics.Where(finding => finding.Code == DocOmittedContentCode).ToArray();
        Assert.Equal(3, findings.Length);
        Assert.Equal(findings.Length, findings.Select(finding => finding.Message).Distinct(StringComparer.Ordinal).Count());
        Assert.True(report.HasLoss);

        using LegacyDocLoadResult reopened = WordDocument.LoadLegacyDocWithReport(new MemoryStream(destination.ToArray()));
        string[] paragraphs = reopened.Document.Paragraphs.Select(paragraph => paragraph.Text).ToArray();
        Assert.Contains("Kept before", paragraphs);
        Assert.Contains("Floating picture", paragraphs);
        Assert.Contains("Scaled text", paragraphs);
        Assert.Contains("Highlighted text", paragraphs);
        Assert.Contains("Kept after", paragraphs);
        Assert.Empty(reopened.Document.Images);

        // The document itself keeps what the DOC file left out.
        Assert.Single(document.Images);
    }

    [Fact]
    public void LegacyDoc_SaveDeliversOneReportPerCall() {
        using WordDocument document = CreateDocumentWithContentDocCannotHold();
        var reports = new List<OfficeConversionReport>();

        document.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc, LossPolicy = OfficeLossPolicy.Report, OnReport = reports.Add });
        Assert.Equal(3, Assert.Single(reports).Diagnostics.Count(finding => finding.Code == DocOmittedContentCode));

        reports.Clear();
        Assert.Throws<OfficeConversionException>(() =>
            document.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc, OnReport = reports.Add }));
        Assert.Equal(3, Assert.Single(reports).Diagnostics.Count(finding => finding.Code == DocOmittedContentCode));
    }

    // An editable conversion used to stop at the writer's first refusal before the loss-aware save could run.
    [Theory]
    [InlineData(OfficeCompatibilityMode.StrictNative, false)]
    [InlineData(OfficeCompatibilityMode.PreferEditable, true)]
    public void LegacyDoc_EditableConversionLeavesOutWhatDocCannotHold(OfficeCompatibilityMode mode, bool expectedOutput) {
        string stem = Path.Combine(_directoryWithFiles, "OmittedConversion-" + Guid.NewGuid().ToString("N"));
        string input = stem + ".docx", output = stem + ".doc";
        try {
            using (WordDocument source = CreateDocumentWithContentDocCannotHold()) source.Save(input);
            var options = new WordDocumentConversionOptions { CompatibilityMode = mode };

            WordDocumentConversionResult result = expectedOutput ? WordDocument.Convert(input, output, options)
                : Assert.Throws<WordDocumentConversionException>(() => WordDocument.Convert(input, output, options)).Result;

            Assert.Equal(expectedOutput, File.Exists(output));
            OfficeConversionDiagnostic[] omitted = result.Report.NativeDiagnostics.Where(finding => finding.Code == DocOmittedContentCode).ToArray();
            Assert.Equal(3, omitted.Length);
            Assert.All(omitted, finding => Assert.Equal(
                expectedOutput ? OfficeCompatibilityState.Dropped : OfficeCompatibilityState.Blocked, finding.CompatibilityState));
            Assert.DoesNotContain(result.Report.Diagnostics, finding => finding.Code == "word-legacy-writer-visual-fallback");
            if (expectedOutput) {
                using LegacyDocLoadResult reopened = WordDocument.LoadLegacyDocWithReport(new MemoryStream(File.ReadAllBytes(output)));
                Assert.Contains(reopened.Document.Paragraphs, paragraph => paragraph.Text == "Kept after");
                Assert.Empty(reopened.Document.Images);
            }
        } finally {
            DeleteIfExists(input);
            DeleteIfExists(output);
        }
    }

    // An imported DOC with content it couldn't load used to be refused for that alone, before the writer looked for more.
    [Fact]
    public void LegacyDoc_RefusalListsImportAndWriterLossesTogether() {
        using WordDocument document = WordDocument.Load(new MemoryStream(
            LegacyDocTestBuilder.CreateSimpleDocWithUnsupportedFeatureStorage("Imported text")));
        document.AddParagraph("Floating picture")
            .AddImage(Path.Combine(_directoryWithImages, "Kulek.jpg"), OfficeIMO.OfficeLength.Pixels(50), OfficeIMO.OfficeLength.Pixels(50),
                options: new WordImageOptions { Wrapping = WordImageTextWrapping.Square });

        OfficeConversionException refusal = Assert.Throws<OfficeConversionException>(() =>
            document.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc }));

        Assert.Contains(refusal.Report.Diagnostics, finding => finding.Code == DocOmittedContentCode
            && finding.Message.Contains("inline pictures", StringComparison.OrdinalIgnoreCase));
        Assert.Contains(refusal.Report.Diagnostics, finding => finding.Code != DocOmittedContentCode
            && finding.LossKind != OfficeConversionLossKind.None);

        var reports = new List<OfficeConversionReport>();
        byte[] bytes = document.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc, LossPolicy = OfficeLossPolicy.Report, OnReport = reports.Add });
        OfficeConversionReport written = Assert.Single(reports);
        Assert.Single(written.Diagnostics, finding => finding.Code == DocOmittedContentCode);
        Assert.Contains(written.Diagnostics, finding => finding.Code != DocOmittedContentCode && finding.LossKind != OfficeConversionLossKind.None);
        using LegacyDocLoadResult reopened = WordDocument.LoadLegacyDocWithReport(new MemoryStream(bytes));
        Assert.Contains(reopened.Document.Paragraphs, paragraph => paragraph.Text == "Imported text");
    }

    // A document setting the format can't express has no element to leave out, so even Report refuses, and the
    // refusal still lists what the save could have left out.
    [Theory]
    [InlineData(OfficeLossPolicy.Fail)]
    [InlineData(OfficeLossPolicy.Report)]
    public void LegacyDoc_SettingTheFormatCannotExpressRefusesUnderEveryPolicy(OfficeLossPolicy lossPolicy) {
        using WordDocument document = CreateDocumentWithContentDocCannotHold();
        document.CompatibilitySettings.CompatibilityMode = WordCompatibilityMode.Word2013;
        document.CompatibilitySettings.DoNotUseIndentAsNumberingTabStop = false;
        byte[] existing = { 1, 2, 3 };
        using var stream = new MemoryStream(existing.ToArray());

        OfficeConversionException refusal = Assert.Throws<OfficeConversionException>(() =>
            document.Save(stream, new WordSaveOptions { Format = WordFileFormat.Doc, LossPolicy = lossPolicy }));

        Assert.Equal(existing, stream.ToArray());
        Assert.IsType<NotSupportedException>(refusal.InnerException);
        OfficeDiagnostic failure = Assert.Single(refusal.Report.Diagnostics, finding => finding.Severity == OfficeDiagnosticSeverity.Error);
        Assert.Contains("DoNotUseIndentAsNumberingTabStop=false", failure.Message);
        Assert.Equal(3, refusal.Report.Diagnostics.Count(finding => finding.Code == DocOmittedContentCode));
    }

    // A setting the format can't express refuses a save loaded from .doc under every policy, and the refusal still
    // lists what the import couldn't load.
    [Theory]
    [InlineData(OfficeLossPolicy.Fail)]
    [InlineData(OfficeLossPolicy.Report)]
    public void LegacyDoc_SettingRefusalListsTheImportLossesToo(OfficeLossPolicy lossPolicy) {
        byte[] source = LegacyDocTestBuilder.CreateSimpleDocWithCompoundPayloadStreams(
            new byte[] { 0x01, 0x00, 0x56, 0x42, 0x41 }, new byte[] { 0x10, 0x20 }, new byte[] { 0x41, 0x58 }, new byte[] { 0x44, 0x41 },
            "Imported text");
        using WordDocument document = WordDocument.Load(new MemoryStream(source));
        Assert.True(document.LegacyDocCompoundFeatures.Count >= 2);
        document.CompatibilitySettings.CompatibilityMode = WordCompatibilityMode.Word2013;
        document.CompatibilitySettings.DoNotUseIndentAsNumberingTabStop = false;
        var reports = new List<OfficeConversionReport>();

        OfficeConversionException refusal = Assert.Throws<OfficeConversionException>(() => document.ToBytes(
            new WordSaveOptions { Format = WordFileFormat.Doc, LossPolicy = lossPolicy, OnReport = reports.Add }));

        Assert.Contains("DoNotUseIndentAsNumberingTabStop=false", refusal.Message);
        Assert.Contains(refusal.Report.Diagnostics, finding => finding.Message.Contains("DoNotUseIndentAsNumberingTabStop=false", StringComparison.Ordinal));
        Assert.Contains(refusal.Report.Diagnostics, finding => finding.Code.StartsWith("doc-", StringComparison.Ordinal)
            && !finding.Message.Contains("DoNotUseIndentAsNumberingTabStop", StringComparison.Ordinal));
        Assert.Equal(refusal.Report.Diagnostics.Count, Assert.Single(reports).Diagnostics.Count);
    }

    [Fact]
    public void LegacyDoc_ReportPolicyKeepsFieldResultTextWhenTheFieldCannotBeWritten() {
        using WordDocument document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph("Before ");
        paragraph.Edit(p => p.Append(
            new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }),
            new Run(new FieldCode(" UNSUPPORTEDFIELD ")),
            new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }),
            new Run(new Text("result text")),
            new Run(new FieldChar { FieldCharType = FieldCharValues.End })));

        Assert.Throws<OfficeConversionException>(() => document.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc }));
        byte[] bytes = document.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc, LossPolicy = OfficeLossPolicy.Report });

        using LegacyDocLoadResult reopened = WordDocument.LoadLegacyDocWithReport(new MemoryStream(bytes));
        Assert.Contains(reopened.Document.Paragraphs, item => item.Text.Contains("result text", StringComparison.Ordinal));
    }
}
