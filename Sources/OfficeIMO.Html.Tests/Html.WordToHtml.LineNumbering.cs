using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;

namespace OfficeIMO.Tests;

public class HtmlWordToHtmlLineNumbering {
    [Fact]
    public void SectionThatNumbersItsLinesIsReportedAsOmitted() {
        using var document = WordDocument.Create();
        document.AddParagraph("Recitals");
        WordSection numbered = document.AddSection();
        numbered.LineNumbering.CountBy = 5;
        document.AddParagraph("Clause 1");

        var result = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions());

        var diagnostic = Assert.Single(result.Report.Diagnostics, item => item.Code == "word-line-numbering-omitted");
        Assert.Equal(OfficeDiagnosticSeverity.Warning, diagnostic.Severity);
        Assert.Equal(OfficeConversionLossKind.Omission, diagnostic.LossKind);
        Assert.StartsWith("Section 2 ", diagnostic.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void DocumentWithoutLineNumbersReportsNoLineNumberingDiagnostic() {
        using var document = WordDocument.Create();
        document.AddParagraph("Recitals");
        document.AddSection();
        document.AddParagraph("Clause 1");

        var result = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions());

        Assert.DoesNotContain(result.Report.Diagnostics, item => item.Code == "word-line-numbering-omitted");
    }
}
