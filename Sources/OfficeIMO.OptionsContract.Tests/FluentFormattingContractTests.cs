using OfficeIMO.Csv;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Csv;
using OfficeIMO.Markdown;
using OfficeIMO.OpenDocument;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.Rtf;
using OfficeIMO.Word;
using System.Globalization;
using System.Text;

namespace OfficeIMO.OptionsContract.Tests;

public sealed class FluentFormattingContractTests {
    [Fact]
    public void ReEnablingUnderlineKeepsTheSelectedStyleOnTheOriginalText() {
        const OfficeTextDecorationStyle pattern = OfficeTextDecorationStyle.Double;
        using var word = WordDocument.Create();
        using var slides = PowerPointDocument.Create();
        using var odt = OdtDocument.Create();
        var paragraph = word.AddParagraph("Word");
        var run = slides.AddSlide().AddTextBox("Slide").Paragraphs.Single().Runs.Single();
        var rtf = RtfDocument.Create().AddParagraph("RTF").Runs.Single();
        var pdf = PdfTextRun.Create("PDF");
        var text = odt.AddParagraph("ODT");
        var rich = new ExcelRichTextRun("Excel");

        Assert.Same(paragraph, paragraph.Bold(value: true).UnderlineStyle(pattern).Underline());
        Assert.Same(run, run.Bold(value: true).UnderlineStyle(pattern).Underline());
        Assert.Same(rtf, rtf.Bold(value: true).UnderlineStyle(pattern).Underline());
        Assert.Same(pdf, pdf.Bold(value: true).UnderlineStyle(pattern).Underline());
        Assert.Same(text, text.Bold(value: true).UnderlineStyle(pattern).Underline());
        Assert.Same(rich, rich.Bold(value: true).UnderlineStyle(pattern).Underline());
        Assert.All(new OfficeTextDecorationStyle?[] { paragraph.UnderlineStyle, run.UnderlineStyle,
            rtf.UnderlineStyle, pdf.UnderlineStyle, text.UnderlineStyle, rich.UnderlineStyle },
            style => Assert.Equal(pattern, style));
    }

    [Fact]
    public void StrikePatternsHaveOneSharedValueAcrossFluentAndPropertyCalls() {
        using var word = WordDocument.Create();
        using var slides = PowerPointDocument.Create();
        var paragraph = word.AddParagraph("Word");
        var run = slides.AddSlide().AddTextBox("Slide").Paragraphs.Single().Runs.Single();
        var rtf = RtfDocument.Create().AddParagraph("RTF").Runs.Single();
        var pdf = PdfTextRun.Create("PDF");
        const OfficeTextDecorationStyle pattern = OfficeTextDecorationStyle.Double;
        Assert.Equal(pattern, paragraph.StrikethroughStyle(pattern).Strikethrough().StrikethroughStyle);
        Assert.Equal(pattern, run.StrikethroughStyle(pattern).Strikethrough().StrikethroughStyle);
        Assert.Equal(pattern, rtf.StrikethroughStyle(pattern).Strikethrough().StrikethroughStyle);
        Assert.Equal(pattern, pdf.StrikethroughStyle(pattern).Strikethrough().StrikethroughStyle);
        Assert.False(paragraph.Strikethrough(false).Strikethrough);
        Assert.False(run.Strikethrough(false).Strikethrough);
        Assert.False(rtf.Strikethrough(false).Strikethrough);
        Assert.False(pdf.Strikethrough(false).Strikethrough);
    }

    [Fact]
    public void ExcelFluentResetSurvivesSerializationAndPreservesUnrelatedStyles() {
        using var book = ExcelDocument.Create();
        var sheet = book.AddSheet("Data");
        var cell = sheet.Cell("A1");
        cell.Value("Alpha").Bold(value: true).UnderlineStyle(OfficeTextDecorationStyle.Double).Underline()
            .Color(OfficeColor.Black).Color(null).FontSize(OfficeLength.Points(18)).FontSize(null)
            .FontFamily("Courier New").FontFamily(null).Baseline(null).HorizontalAlignment(null).VerticalAlignment(null);
        var run = new ExcelRichTextRun("Beta").UnderlineStyle(OfficeTextDecorationStyle.Double).UnderlineStyle(null);
        Assert.False(run.Underline);
        sheet.Cell("A2").RichText(run);
        using var reopened = ExcelDocument.Load(new MemoryStream(book.ToBytes()));
        var saved = reopened.Sheets[0].Cell("A1");
        Assert.True(saved.Bold);
        Assert.Equal(OfficeTextDecorationStyle.Double, saved.UnderlineStyle);
        Assert.NotEqual(OfficeLength.Points(18), saved.FontSize);
        Assert.NotEqual("Courier New", saved.FontFamily);
        Assert.False(Assert.Single(reopened.Sheets[0].Cell("A2").GetRichText()).Underline);
        saved.UnderlineStyle(null);
        Assert.False(saved.Underline);
    }

    [Fact]
    public void TableHeaderNamedArgumentsMatchTheCorrespondingOptions() {
        Type[] owners = {
            typeof(ExcelSheet), typeof(ExcelDocument), typeof(ExcelRange), typeof(ExcelTable),
            typeof(ExcelColumnFormatPlan), typeof(ExcelColumnFormatRule), typeof(ExcelSheetScope),
            typeof(WordPaperStyle), typeof(PowerPointTable), typeof(PowerPointSlide),
            typeof(PdfContentBuilder), typeof(PdfDocument)
        };
        var parameters = owners.SelectMany(type => type.GetMethods())
            .SelectMany(method => method.GetParameters())
            .Where(parameter => parameter.ParameterType == typeof(bool))
            .ToArray();

        Assert.DoesNotContain(parameters, parameter => parameter.Name is "includeHeaders" or "includeHeader" or "hasHeader");
        Assert.Contains(parameters, parameter => parameter.Member.DeclaringType == typeof(WordPaperStyle)
            && parameter.Member.Name == nameof(WordPaperStyle.AddKeyValueTable) && parameter.Name == "includeHeaderRow");
        Assert.Contains(parameters, parameter => parameter.Member.DeclaringType == typeof(ExcelSheet)
            && parameter.Member.Name == nameof(ExcelSheet.AddTable) && parameter.Name == "hasHeaderRow");
    }

    [Fact]
    public void HeaderFluentCallsDistinguishInputFromOutput() {
        var input = new CsvLoadOptions().HasHeaderRow(false).Headers(new[] { "Name", "Value" });
        var output = new CsvSaveOptions().IncludeHeaderRow(false).Delimiter(';');
        Assert.False(new ExcelCsvExportOptions().HasHeaderRow(false).HasHeaderRow);
        Assert.False(new CsvExcelExportOptions().IncludeHeaderRow(false).IncludeHeaderRow);
        var csv = CsvDocument.Parse("Alpha,42\n", input);
        Assert.Equal(new[] { "Name", "Value" }, csv.Headers);
        Assert.Equal("Alpha;42", csv.ToCsv(output).Trim());

        var table = MarkdownDocument.Create().AddTable(t => t.Headers("Old").Headers("Name", "Value"));
        Assert.Equal(csv.Headers, table.Headers);
    }

    [Fact]
    public void InvalidVbaLimitsAreRejectedEvenWithoutAnAttachedProject() {
        using var book = ExcelDocument.Create();
        using var word = WordDocument.Create();
        using var slides = PowerPointDocument.Create();
        var options = new OfficeVbaReadOptions { MaxExpandedBytes = 0 };
        foreach (Action read in new Action[] { () => book.GetVbaProject(options), () => word.GetVbaProject(options), () => slides.GetVbaProject(options) }) {
            Assert.Equal(nameof(options.MaxExpandedBytes), Assert.Throws<ArgumentOutOfRangeException>(read).ParamName);
        }
        byte[] data = { 1, 2, 3 };
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => word.SetVbaProjectBytes(new MemoryStream(data), maxBytes: 2));
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => book.SetVbaProjectBytes(new MemoryStream(data), maxBytes: 2));
        Assert.Null(word.GetVbaProject());
        Assert.Null(book.GetVbaProject());
    }

    [Fact]
    public void WritableFormattingAndDecodingOptionsAreIsolatedAcrossClones() {
        var encoding = (Encoding)Encoding.UTF8.Clone();
        var settings = new CsvLoadOptions { Encoding = encoding, Culture = new CultureInfo("en-US") };
        var copy = settings.Clone();
        copy.Encoding!.DecoderFallback = DecoderFallback.ExceptionFallback;
        copy.Culture.NumberFormat.NumberDecimalSeparator = "!";
        Assert.NotSame(DecoderFallback.ExceptionFallback, encoding.DecoderFallback);
        Assert.Equal(".", settings.Culture.NumberFormat.NumberDecimalSeparator);
        var options = new Excel.Pdf.ExcelPdfExportOptions { Culture = settings.Culture };
        options.Clone().Culture!.DateTimeFormat.ShortDatePattern = "yyyyMMdd";
        Assert.NotEqual("yyyyMMdd", settings.Culture.DateTimeFormat.ShortDatePattern);
    }
}
