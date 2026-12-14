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
