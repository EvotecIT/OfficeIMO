using System.IO.Compression;
using OfficeIMO.Drawing;
using OfficeIMO.Epub;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Csv;
using OfficeIMO.OpenDocument;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.OpenDocument;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenDocument;

namespace OfficeIMO.Tests;

/// <summary>Damaged and unusual files either convert or fail as an invalid file, never with a raw parser exception.</summary>
public sealed class OfficeConverterDamagedInputTests {
    [Fact]
    public async Task EpubChaptersMayUseHtmlEntitiesWithoutADoctype() {
        EpubPublication book = EpubPublication.Create(new EpubPublicationCreateOptions { Title = "Book", Language = "en", Identifier = "urn:officeimo:entities" });
        book.AddChapter("one", "EPUB/one.xhtml", "One", "<p>Caf#ENTITY# &amp; tea</p>");
        byte[] input = Edit(book.ToBytes(), "EPUB/one.xhtml", xml => xml.Replace("#ENTITY#", "&eacute;&nbsp;&mdash;", StringComparison.Ordinal));

        using PdfDocument pdf = PdfDocument.Load(await ConvertToPdfAsync(input, ".epub"));

        Assert.Contains("Caf\u00e9 \u2014 & tea", pdf.ExtractText().Replace('\u00a0', ' '), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(".docx", "word/styles.xml")]
    [InlineData(".docx", "word/footnotes.xml")]
    [InlineData(".xlsx", "xl/worksheets/sheet1.xml")]
    [InlineData(".xlsx", "xl/styles.xml")]
    [InlineData(".pptx", "ppt/slides/slide1.xml")]
    public async Task MalformedPartsFailTheConversionAsAnInvalidFile(string format, string part) {
        byte[] input = Edit(Author(format), part, xml => xml.Substring(0, xml.Length - 12));

        await Assert.ThrowsAsync<OfficeInvalidFileException>(() => ConvertToPdfAsync(input, format));
    }

    [Fact]
    public void WorksheetWithoutCellsBecomesAnEmptyCsvFile() {
        using ExcelDocument workbook = ExcelDocument.Create();
        using var csv = new MemoryStream();

        workbook.AddSheet("Empty").SaveAsCsv(csv);

        Assert.Equal("", Encoding.UTF8.GetString(csv.ToArray()).Trim('\uFEFF', '\r', '\n'));
    }

    [Fact]
    public void EmptyPartsStoredByDotNetZipArchiveDoNotBlockSaving() {
        // ZipArchive stores an empty entry and still sets the Deflate level flags in its header.
        byte[] input = Edit(Author(".docx"), "word/webSettings.xml", _ => "");
        using WordDocument document = WordDocument.Load(new MemoryStream(input));
        document.AddParagraph("Added");

        using WordDocument saved = WordDocument.Load(new MemoryStream(document.ToBytes()));

        Assert.Contains(saved.Paragraphs, paragraph => paragraph.Text == "Added");
    }

    [Fact]
    public async Task TableRowWithFewerCellsThanTheGridStillConverts() {
        using PowerPointDocument deck = PowerPointDocument.Create();
        PowerPointTable table = deck.AddSlide().AddTable(2, 2);
        table.GetCell(0, 0).Text = "Kept";
        byte[] input = Edit(deck.ToBytes(), "ppt/slides/slide1.xml", xml => {
            int end = xml.LastIndexOf("</a:tc>", StringComparison.Ordinal) + "</a:tc>".Length;
            return xml.Remove(xml.LastIndexOf("<a:tc>", StringComparison.Ordinal), end - xml.LastIndexOf("<a:tc>", StringComparison.Ordinal));
        });

        using PdfDocument pdf = PdfDocument.Load(await ConvertToPdfAsync(input, ".pptx"));
        Assert.Contains("Kept", pdf.ExtractText(), StringComparison.Ordinal);
        using PowerPointDocument damaged = PowerPointDocument.Load(new MemoryStream(input));
        using OdpDocument odp = damaged.ToOdp();
        Assert.NotEmpty(odp.Slides);
    }

    [Fact]
    public async Task ShortTableRowKeepsTheColumnsOfTheGrid() {
        using PowerPointDocument deck = PowerPointDocument.Create();
        PowerPointTable table = deck.AddSlide().AddTable(1, 3);
        table.GetCell(0, 0).Text = "First";
        table.GetCell(0, 1).Text = "Second";
        byte[] complete = deck.ToBytes();
        byte[] damaged = Edit(complete, "ppt/slides/slide1.xml", xml => {
            int start = xml.LastIndexOf("<a:tc>", StringComparison.Ordinal);
            return xml.Remove(start, xml.LastIndexOf("</a:tc>", StringComparison.Ordinal) + "</a:tc>".Length - start);
        });

        Assert.Equal(await SecondColumnAsync(complete), await SecondColumnAsync(damaged), 3);

        static async Task<double> SecondColumnAsync(byte[] input) {
            using PdfDocument pdf = PdfDocument.Load(await ConvertToPdfAsync(input, ".pptx"));
            return Assert.Single(pdf.Pages[0].GetTextSpans(), span => span.Text.Contains("Second", StringComparison.Ordinal)).X;
        }
    }

    [Fact]
    public async Task ShortTableRowKeepsTextAfterASpanWithoutPlaceholders() {
        using PowerPointDocument deck = PowerPointDocument.Create();
        PowerPointTable table = deck.AddSlide().AddTable(1, 3);
        table.GetCell(0, 0).Text = "Wide";
        table.GetCell(0, 1).Text = "Next";
        byte[] input = Edit(deck.ToBytes(), "ppt/slides/slide1.xml", xml => {
            int start = xml.LastIndexOf("<a:tc>", StringComparison.Ordinal);
            xml = xml.Remove(start, xml.LastIndexOf("</a:tc>", StringComparison.Ordinal) + "</a:tc>".Length - start);
            return xml.Insert(xml.IndexOf("<a:tc>", StringComparison.Ordinal) + "<a:tc".Length, " gridSpan=\"2\"");
        });

        using PdfDocument pdf = PdfDocument.Load(await ConvertToPdfAsync(input, ".pptx"));
        Assert.Contains("Next", pdf.ExtractText(), StringComparison.Ordinal);
        using PowerPointDocument damaged = PowerPointDocument.Load(new MemoryStream(input));
        using PowerPointDocument untouched = PowerPointDocument.Load(new MemoryStream(input));
        Assert.Equal(1, untouched.ReplaceAll("Next", "Next"));
        Assert.Equal(1, damaged.Slides[0].ReplaceAll("Wide", "Wide"));
        using OdpDocument odp = damaged.ToOdp();
        Assert.Equal("Next", odp.Slides[0].Shapes.OfType<OdpTable>().Single().Cell(0, 2).Text);
    }

    [Fact]
    public void WorkbookSheetWithoutANameIsAnInvalidFile() {
        byte[] input = Edit(Author(".xlsx"), "xl/workbook.xml", xml => xml.Replace("name=\"Data\"", "name=\"\"", StringComparison.Ordinal));

        Assert.Throws<OfficeInvalidFileException>(() => {
            using ExcelDocument workbook = ExcelDocument.Load(new MemoryStream(input));
            _ = workbook.Sheets.Count;
        });
    }

    [Fact]
    public async Task PictureMissingFromTheDocumentDoesNotStopThePdf() {
        using WordDocument source = WordDocument.Create();
        source.AddParagraph("Kept text").AddImage(OfficeRasterImageEncoder.Encode(new OfficeRasterImage(4, 4, OfficeColor.Black), OfficeImageExportFormat.Png),
            OfficeLength.Points(40), OfficeLength.Points(40));
        byte[] input = Edit(source.ToBytes(), "word/document.xml", xml =>
            System.Text.RegularExpressions.Regex.Replace(xml, "r:embed=\"[^\"]*\"", "r:embed=\"missing\""));

        using PdfDocument pdf = PdfDocument.Load(await ConvertToPdfAsync(input, ".docx"));

        Assert.Contains("Kept text", pdf.ExtractText(), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("w:w=\"bad\"")]
    [InlineData("")]
    public void UnreadableGridWidthKeepsItsColumn(string width) {
        using WordDocument source = WordDocument.Create();
        source.AddTable(1, 3).GridColumnWidths = new[] { OfficeLength.Points(50), OfficeLength.Points(60), OfficeLength.Points(150) };
        byte[] input = Edit(source.ToBytes(), "word/document.xml", xml => xml.Replace("w:w=\"1200\"", width, StringComparison.Ordinal));

        using WordDocument damaged = WordDocument.Load(new MemoryStream(input));

        Assert.Equal(new[] { 50D, 0D, 150D }, damaged.Tables[0].GridColumnWidths.Select(length => length.ToPoints()));
        damaged.Tables[0].Width = WordTableWidth.Length(OfficeLength.Points(300));
        Assert.True(damaged.Tables[0].GridColumnWidths[1].ToPoints() > 1D);
    }

    [Fact]
    public void BadOpenDocumentLengthsDoNotFailTheConversion() {
        using WordDocument source = WordDocument.Create();
        source.AddParagraph("Kept text").AddImage(OfficeRasterImageEncoder.Encode(new OfficeRasterImage(4, 4, OfficeColor.Black), OfficeImageExportFormat.Png),
            OfficeLength.Points(40), OfficeLength.Points(40));
        using OdtDocument odt = source.ToOdt();
        byte[] input = Edit(odt.ToBytes(), "content.xml", xml =>
            System.Text.RegularExpressions.Regex.Replace(xml, "svg:(width|height)=\"[^\"]*\"", "svg:$1=\"wide\""));

        using OdtDocument damaged = OdtDocument.Load(new MemoryStream(input));
        using WordDocument converted = damaged.ToWord();

        Assert.Contains(converted.Paragraphs, paragraph => paragraph.Text.Contains("Kept text", StringComparison.Ordinal));
    }

    [Theory]
    [InlineData(".docx", "word/document.xml", "<w:p>", "<w:p><w:pPr><w:jc w:val=\"nowhere\"/></w:pPr>")]
    [InlineData(".docx", "word/document.xml", "<w:body>", "<w:body><w:altChunk r:id=\"missing\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"/>")]
    public async Task PartsWithoutTheirContentFailTheConversionAsAnInvalidFile(string format, string part, string content, string damaged) {
        byte[] input = Edit(Author(format), part, xml => xml.Replace(content, damaged, StringComparison.Ordinal));

        await Assert.ThrowsAsync<OfficeInvalidFileException>(() => ConvertToPdfAsync(input, format));
    }

    [Fact]
    public void ImagesOfADamagedSlideFailAsAnInvalidFile() {
        byte[] input = Edit(Author(".pptx"), "ppt/slides/slide1.xml", xml => xml.Replace("<a:t>", "<a:t>&#1;", StringComparison.Ordinal));

        Assert.Throws<OfficeInvalidFileException>(() => {
            using PowerPointDocument damaged = PowerPointDocument.Load(new MemoryStream(input));
            damaged.ToImages();
        });
    }

    private static byte[] Author(string format) {
        switch (format) {
            case ".docx":
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph("Body").AddFootnote("Note");
                    return document.ToBytes();
                }
            case ".xlsx":
                using (ExcelDocument workbook = ExcelDocument.Create()) {
                    workbook.AddSheet("Data").Cell(1, 1).Value("Value");
                    return workbook.ToBytes();
                }
            default:
                using (PowerPointDocument deck = PowerPointDocument.Create()) {
                    deck.AddSlide().AddTextBox("Text");
                    return deck.ToBytes();
                }
        }
    }

    private static async Task<byte[]> ConvertToPdfAsync(byte[] input, string source) {
        string folder = Directory.CreateTempSubdirectory("officeimo-damaged-").FullName;
        try {
            string path = Path.Combine(folder, "input" + source), output = Path.Combine(folder, "output.pdf");
            File.WriteAllBytes(path, input);
            await OfficeConverter.ConvertAsync(path, output);
            return File.ReadAllBytes(output);
        } finally {
            Directory.Delete(folder, recursive: true);
        }
    }

    private static byte[] Edit(byte[] package, string part, Func<string, string> change) {
        using var stream = new MemoryStream();
        stream.Write(package, 0, package.Length);
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true)) {
            ZipArchiveEntry entry = Assert.Single(zip.Entries, item => item.FullName == part);
            string content;
            using (var reader = new StreamReader(entry.Open())) content = reader.ReadToEnd();
            string changed = change(content);
            Assert.NotEqual(content, changed);
            entry.Delete();
            using var writer = new StreamWriter(zip.CreateEntry(part, CompressionLevel.Fastest).Open(), new UTF8Encoding(false));
            writer.Write(changed);
        }
        return stream.ToArray();
    }
}
