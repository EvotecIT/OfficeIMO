using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void SaveAsPdf_PreservesSignedTableIndentInBodyAndColumns(bool nativeDoc, bool columns) {
        using WordDocument source = WordDocument.Create();
        if (columns) source.Sections[0].ColumnCount = 2;
        WordTable baseline = source.AddTable(1, 1, WordTableStyle.TableGrid);
        Configure(baseline, "MarkerDefault");
        source.AddParagraph("Gap");
        WordTable indented = source.AddTable(1, 1, WordTableStyle.TableGrid);
        Configure(indented, "MarkerNegative");
        indented.StyleDetails!.TableIndentation = global::OfficeIMO.OfficeLength.Points(-5.4);
        using WordDocument reopened = WordDocument.Load(new MemoryStream(nativeDoc
            ? source.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc }) : source.ToBytes()));
        Assert.Equal(global::OfficeIMO.OfficeLength.Points(-5.4), reopened.Tables[1].StyleDetails!.TableIndentation);
        byte[] bytes = reopened.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(500),OfficeIMO.OfficeLength.Points(400)),
            Margins = OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(40)),
            PdfOptions = { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() }
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        using var pdf = PdfPigDocument.Open(bytes);
        var words = pdf.GetPage(1).GetWords().ToArray();
        var original = Assert.Single(words, word => word.Text == "MarkerDefault");
        var shifted = Assert.Single(words, word => word.Text == "MarkerNegative");
        Assert.Equal(-5.4, shifted.BoundingBox.Left - original.BoundingBox.Left, 2);

        static void Configure(WordTable table, string marker) {
            table.LayoutMode = WordTableLayoutMode.Fixed;
            table.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(3600) * 635)));
            WordTableCell cell = table.Rows[0].Cells[0];
            cell.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(3600) * 635)));
            cell.PaddingLeft = global::OfficeIMO.OfficeLength.Zero; cell.PaddingRight = global::OfficeIMO.OfficeLength.Zero;
            cell.Paragraphs[0].Text = marker;
        }
    }
}
