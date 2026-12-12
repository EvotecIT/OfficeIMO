using System.Text;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Markdown.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Pdf;
using OfficeIMO.Rtf;
using OfficeIMO.Rtf.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Pdf.Benchmarks.Comparisons;

public enum PdfFormatConversionKind {
    Docx,
    Xlsx,
    Pptx,
    Html,
    Markdown,
    Rtf
}

public enum PdfFormatConversionProfile {
    Flat,
    Structured
}

internal sealed record PdfFormatConversionScenario(
    PdfFormatConversionKind Kind,
    byte[] SourceBytes,
    IReadOnlyList<string> RequiredText,
    Func<byte[]> ConvertToPdf) {
    private const string Heading = "FORMAT PDF BENCHMARK";
    private const string StructureMarker = "NESTED-STRUCTURE-MARKER";

    internal static PdfFormatConversionScenario Create(
        PdfFormatConversionKind kind,
        PdfCore.PdfTextFallbackFeatures? textFallbacksOverride = null,
        int recordCount = PdfFormatConversionRecordManifest.RecordCount,
        PdfFormatConversionProfile profile = PdfFormatConversionProfile.Flat) {
        ArgumentOutOfRangeException.ThrowIfLessThan(recordCount, 1);

        byte[] source = kind switch {
            PdfFormatConversionKind.Docx => CreateDocx(recordCount, profile),
            PdfFormatConversionKind.Xlsx => CreateXlsx(recordCount, profile),
            PdfFormatConversionKind.Pptx => CreatePptx(),
            PdfFormatConversionKind.Html => CreateHtml(recordCount, profile),
            PdfFormatConversionKind.Markdown => CreateMarkdown(recordCount, profile),
            PdfFormatConversionKind.Rtf => CreateRtf(),
            _ => throw new ArgumentOutOfRangeException(nameof(kind))
        };

        return new PdfFormatConversionScenario(
            kind,
            source,
            PdfFormatConversionRecordManifest.CreateRequiredText(
                Heading,
                kind is PdfFormatConversionKind.Pptx or PdfFormatConversionKind.Rtf
                    ? PdfFormatConversionRecordManifest.RecordCount
                    : recordCount,
                profile == PdfFormatConversionProfile.Structured &&
                    kind is PdfFormatConversionKind.Docx or PdfFormatConversionKind.Xlsx or PdfFormatConversionKind.Html or PdfFormatConversionKind.Markdown
                        ? StructureMarker
                        : null),
            () => Convert(kind, source, textFallbacksOverride));
    }

    private static byte[] Convert(
        PdfFormatConversionKind kind,
        byte[] source,
        PdfCore.PdfTextFallbackFeatures? textFallbacksOverride) {
        using var stream = new MemoryStream(source, writable: false);
        return kind switch {
            PdfFormatConversionKind.Docx => ConvertDocx(stream, textFallbacksOverride),
            PdfFormatConversionKind.Xlsx => ConvertXlsx(stream, textFallbacksOverride),
            PdfFormatConversionKind.Pptx => ConvertPptx(stream, textFallbacksOverride),
            PdfFormatConversionKind.Html => ConvertHtml(source, textFallbacksOverride),
            PdfFormatConversionKind.Markdown => ConvertMarkdown(source, textFallbacksOverride),
            PdfFormatConversionKind.Rtf => ConvertRtf(stream),
            _ => throw new ArgumentOutOfRangeException(nameof(kind))
        };
    }

    private static byte[] ConvertRtf(Stream stream) {
        RtfDocument document = RtfDocument.Load(stream).Document;
        using PdfCore.PdfDocument pdf = document.ToPdf();
        return pdf.ToBytes();
    }

    private static byte[] ConvertDocx(Stream stream, PdfCore.PdfTextFallbackFeatures? textFallbacksOverride) {
        using WordDocument document = WordDocument.Load(stream);
        using PdfCore.PdfDocument pdf = textFallbacksOverride.HasValue
            ? document.ToPdf(new WordPdfExportOptions { PdfOptions = { TextFallbacks = textFallbacksOverride.Value } })
            : document.ToPdf();
        return pdf.ToBytes();
    }

    private static byte[] ConvertXlsx(Stream stream, PdfCore.PdfTextFallbackFeatures? textFallbacksOverride) {
        using ExcelDocument document = ExcelDocument.Load(stream);
        using PdfCore.PdfDocument pdf = textFallbacksOverride.HasValue
            ? document.ToPdf(new ExcelPdfExportOptions { PdfOptions = { TextFallbacks = textFallbacksOverride.Value } })
            : document.ToPdf();
        return pdf.ToBytes();
    }

    private static byte[] ConvertPptx(Stream stream, PdfCore.PdfTextFallbackFeatures? textFallbacksOverride) {
        using PowerPointDocument presentation = PowerPointDocument.Load(stream);
        using PdfCore.PdfDocument pdf = textFallbacksOverride.HasValue
            ? presentation.ToPdf(new PowerPointPdfExportOptions { PdfOptions = { TextFallbacks = textFallbacksOverride.Value } })
            : presentation.ToPdf();
        return pdf.ToBytes();
    }

    private static byte[] ConvertHtml(byte[] source, PdfCore.PdfTextFallbackFeatures? textFallbacksOverride) {
        HtmlConversionDocument document = HtmlConversionDocument.Parse(Encoding.UTF8.GetString(source));
        using PdfCore.PdfDocument pdf = textFallbacksOverride.HasValue
            ? document.ToPdf(new HtmlPdfExportOptions { PdfOptions = { TextFallbacks = textFallbacksOverride.Value } })
            : document.ToPdf();
        return pdf.ToBytes();
    }

    private static byte[] ConvertMarkdown(byte[] source, PdfCore.PdfTextFallbackFeatures? textFallbacksOverride) {
        using OfficeIMO.Markdown.MarkdownDocument document = OfficeIMO.Markdown.MarkdownDocument.Parse(Encoding.UTF8.GetString(source));
        using PdfCore.PdfDocument pdf = textFallbacksOverride.HasValue
            ? document.ToPdf(new MarkdownPdfExportOptions { PdfOptions = { TextFallbacks = textFallbacksOverride.Value } })
            : document.ToPdf();
        return pdf.ToBytes();
    }

    private static byte[] CreateDocx(int recordCount, PdfFormatConversionProfile profile) {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph(Heading).Style(WordParagraphStyles.Heading1);
        if (profile == PdfFormatConversionProfile.Structured) {
            WordList list = document.AddList(WordListStyle.Bulleted);
            for (int index = 1; index <= recordCount; index++) {
                list.AddItem(PdfFormatConversionRecordManifest.RecordLine(index));
            }

            WordTable table = document.AddTable(2, 2, WordTableStyle.TableGrid);
            table.Rows[0].Cells[0].Paragraphs[0].Text = "Structured table";
            table.Rows[0].Cells[1].Paragraphs[0].Text = "Wrapped table value for layout measurement";
            table.Rows[1].Cells[0].Paragraphs[0].Text = "Nested table host";
            WordTable nested = table.Rows[1].Cells[0].AddTable(1, 1, WordTableStyle.TableGrid);
            nested.Rows[0].Cells[0].Paragraphs[0].Text = StructureMarker;
            table.Rows[1].Cells[1].Paragraphs[0].Text = "Trailing cell";
        } else {
            for (int index = 1; index <= recordCount; index++) {
                document.AddParagraph(PdfFormatConversionRecordManifest.RecordLine(index));
            }
        }
        return document.ToBytes();
    }

    private static byte[] CreateXlsx(int recordCount, PdfFormatConversionProfile profile) {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Report");
        sheet.Cell(1, 1).Value(Heading);
        sheet.Cell(2, 1).Value("Record");
        sheet.Cell(2, 2).Value("Description");
        sheet.Cell(2, 3).Value("Amount");
        sheet.Cell(2, 4).Value("Status");
        for (int index = 1; index <= recordCount; index++) {
            int row = index + 2;
            sheet.Cell(row, 1).Value(PdfFormatConversionRecordManifest.RecordMarker(index));
            sheet.Cell(row, 2).Value(PdfFormatConversionRecordManifest.CustomerMarker(index) + " " + PdfFormatConversionRecordManifest.Description);
            sheet.Cell(row, 3).Value(PdfFormatConversionRecordManifest.AmountMarker(index));
            sheet.Cell(row, 4).Value(PdfFormatConversionRecordManifest.StatusMarker(index));
        }
        sheet.ColumnWidth(1, ExcelColumnWidth.Characters(18));
        sheet.ColumnWidth(2, ExcelColumnWidth.Characters(54));
        sheet.ColumnWidth(3, ExcelColumnWidth.Characters(16));
        sheet.ColumnWidth(4, ExcelColumnWidth.Characters(23));
        sheet.PageSetup.FitToWidth = 1;
        sheet.PageSetup.FitToHeight = 0;
        if (profile == PdfFormatConversionProfile.Structured) {
            ExcelSheet details = document.AddSheet("Structured");
            details.Cell(1, 1).Value(StructureMarker);
            details.Cell(2, 1).Value("This second worksheet verifies multi-sheet pagination and wrapped cell projection.");
            details.ColumnWidth(1, ExcelColumnWidth.Characters(28));
        }
        return document.ToBytes();
    }

    private static byte[] CreatePptx() {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        for (int slideIndex = 0; slideIndex < 12; slideIndex++) {
            PowerPointSlide slide = presentation.AddSlide();
            int first = (slideIndex * 10) + 1;
            string content = string.Join("\n", Enumerable.Range(first, 10).Select(PdfFormatConversionRecordManifest.RecordLine));
            slide.AddTextBox(
                slideIndex == 0 ? Heading + "\n" + content : content,left: global::OfficeIMO.OfficeLength.Points(36),top: global::OfficeIMO.OfficeLength.Points(28),width: global::OfficeIMO.OfficeLength.Points(640),height: global::OfficeIMO.OfficeLength.Points(460));
        }
        return presentation.ToBytes();
    }

    private static byte[] CreateHtml(int recordCount, PdfFormatConversionProfile profile) {
        var html = new StringBuilder("<!doctype html><html><head><meta charset='utf-8'><style>body{font:10pt sans-serif}p{margin:0 0 4pt}</style></head><body>")
            .Append("<h1>").Append(Heading).Append("</h1>");
        for (int index = 1; index <= recordCount; index++) {
            html.Append("<p>").Append(PdfFormatConversionRecordManifest.RecordLine(index)).Append("</p>");
        }
        if (profile == PdfFormatConversionProfile.Structured) {
            html.Append("<table><tr><td>Outer<table><tr><td>")
                .Append(StructureMarker)
                .Append("</td></tr></table></td><td>Trailing cell</td></tr></table>");
        }
        return Encoding.UTF8.GetBytes(html.Append("</body></html>").ToString());
    }

    private static byte[] CreateMarkdown(int recordCount, PdfFormatConversionProfile profile) {
        var markdown = new StringBuilder("# ").Append(Heading).Append("\n\n");
        for (int index = 1; index <= recordCount; index++) {
            markdown.Append("- ").Append(PdfFormatConversionRecordManifest.RecordLine(index)).Append('\n');
        }
        if (profile == PdfFormatConversionProfile.Structured) {
            markdown.Append("\n  - ").Append(StructureMarker).Append("\n\n")
                .Append("| Structured table | Value |\n|---|---|\n")
                .Append("| Wrapping and pagination | Trailing cell |\n");
        }
        return Encoding.UTF8.GetBytes(markdown.ToString());
    }

    private static byte[] CreateRtf() {
        RtfDocument document = RtfDocument.Create();
        document.AddParagraph(Heading).Style(1);
        for (int index = 1; index <= PdfFormatConversionRecordManifest.RecordCount; index++) {
            document.AddParagraph(PdfFormatConversionRecordManifest.RecordLine(index));
        }
        return document.ToBytes();
    }

}
