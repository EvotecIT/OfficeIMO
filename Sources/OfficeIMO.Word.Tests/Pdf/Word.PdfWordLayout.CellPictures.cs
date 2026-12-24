using OfficeIMO.Word.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Pdf;
using UglyToad.PdfPig.Graphics.Operations.General;
using UglyToad.PdfPig.Graphics.Operations;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

// Pictures anchored in table cells.
public sealed partial class WordPdfWordLayoutTests {
    // A picture anchored in a cell counts only when the cell centers its content or aligns it to the bottom.
    [Theory]
    [InlineData("top", 0D)]
    [InlineData("center", 0.5D)]
    [InlineData("bottom", 1D)]
    public void SaveAsPdf_PictureAnchoredInACellFollowsItsAlignment(string alignment, double share) {
        const double rowHeight = 120D, height = 40D, offset = 10D;
        string Rows(string picture) => Paragraph("TOP", 240) + Table(400D,
            Row(Cell(200D, Paragraph("CELL", 240, picture), $"<w:vAlign w:val=\"{alignment}\"/>") + Cell(200D, Paragraph("SIDE", 240)), rowHeight)) + Paragraph("END", 240);
        using PdfPigDocument with = Render(Rows(AnchoredPicture(60D, height, 90D, offset, "<wp:wrapNone/>", 0, "column")));
        var page = with.GetPage(1);
        var picture = Assert.Single(page.GetImages()).BoundingBox;
        double cellTop = Assert.Single(page.GetWords(), word => word.Text == "SIDE").BoundingBox.Top;
        double textTop = Assert.Single(page.GetWords(), word => word.Text == "CELL").BoundingBox.Top;
        Assert.Equal(share * (rowHeight - height - offset), cellTop - textTop, 1D);
        // The text's ascent leaves a few points above it, so the picture stands less than its offset below the text's top.
        Assert.InRange(textTop - picture.Top, offset - 4D, offset - 1D);
        Assert.Equal(picture.Left, Assert.Single(page.GetWords(), word => word.Text == "CELL").BoundingBox.Left + 90D, 1.5D);
    }

    // The room that the alignment keeps ends below the bottom effect extent. A picture turned nearer to upright
    // than to level takes its width as its height, around the same center.
    [Theory]
    [InlineData(0, 0D, 32D)]
    [InlineData(44, 0D, 32D)]
    [InlineData(45, 0D, 52D)]
    [InlineData(90, 0D, 52D)]
    [InlineData(134, 0D, 52D)]
    [InlineData(135, 0D, 32D)]
    [InlineData(270, 0D, 52D)]
    [InlineData(-45, 0D, 32D)]
    [InlineData(0, 8D, 40D)]
    [InlineData(90, 20D, 72D)]
    public void SaveAsPdf_PictureAnchoredInACellIsAlignedByItsTurnedFrame(int rotation, double effect, double bottom) {
        const double rowHeight = 120D;
        string picture = AnchoredPicture(60D, 20D, 60D, 12D, "<wp:wrapNone/>", 0, "column")
            .Replace("<a:xfrm>", $"<a:xfrm rot=\"{rotation * 60000}\">")
            .Replace("<wp:effectExtent l=\"0\" t=\"0\" r=\"0\" b=\"0\"/>", $"<wp:effectExtent l=\"0\" t=\"0\" r=\"0\" b=\"{Emus(effect)}\"/>");
        using PdfPigDocument pdf = Render(Paragraph("TOP", 240) + Table(400D, Row(Cell(200D, Paragraph("CELL", 240, picture),
            "<w:vAlign w:val=\"bottom\"/>") + Cell(200D, Paragraph("SIDE", 240)), rowHeight)) + Paragraph("END", 240));
        Assert.Equal(rowHeight - bottom, Baseline(pdf, "SIDE") - Baseline(pdf, "CELL"), 0.5D);
    }

    // A header row brings its picture back on every page.
    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    public void SaveAsPdf_PictureAnchoredInAHeaderRowIsRepeated(int behind) {
        string header = Row(Cell(200D, Paragraph("HEAD", 240, AnchoredPicture(60D, 20D, 60D, 6D, "<wp:wrapNone/>", behind, "column"))), 40D)
            .Replace("<w:trPr>", "<w:trPr><w:tblHeader/>");
        using PdfPigDocument pdf = Render(Table(200D, header + string.Concat(Enumerable.Range(0, 30).Select(row =>
            Row(Cell(200D, Paragraph("ROW" + row, 240)), 40D)))) + Paragraph("END", 240));
        Assert.Equal(2, pdf.NumberOfPages);
        double[] offsets = pdf.GetPages().Select(page => Assert.Single(page.GetWords(), word => word.Text == "HEAD").BoundingBox.Top -
            Assert.Single(page.GetImages()).BoundingBox.Top).ToArray();
        Assert.Equal(offsets[0], offsets[1], 0.1D);
    }

    // The offset of the picture starts at the top of the cell: the space before its paragraph moves only the text.
    [Theory]
    [InlineData(12D)]
    [InlineData(30D)]
    public void SaveAsPdf_PictureAnchoredInACellIgnoresTheSpaceBeforeItsParagraph(double before) {
        PdfPigDocument Document(double space) => Render(Paragraph("TOP", 240) + Table(200D, Row(Cell(200D,
            Paragraph("CELL", 240, AnchoredPicture(60D, 40D, 90D, 4D, "<wp:wrapNone/>", 0, "column"))
                .Replace("w:before=\"0\"", $"w:before=\"{Twips(space)}\"")))) + Paragraph("END", 240));
        using PdfPigDocument with = Document(before);
        using PdfPigDocument without = Document(0D);
        Assert.Equal(before, Baseline(without, "CELL") - Baseline(with, "CELL"), 0.1D);
        Assert.Equal(Assert.Single(without.GetPage(1).GetImages()).BoundingBox.Top, Assert.Single(with.GetPage(1).GetImages()).BoundingBox.Top, 0.1D);
    }

    // The picture of a merged cell stands at the cell's top, or is centered with its text over all the rows.
    [Theory]
    [InlineData("top", 0D)]
    [InlineData("center", 0.5D)]
    public void SaveAsPdf_PictureAnchoredInAMergedCellIsKept(string alignment, double share) {
        const double rowHeight = 30D, height = 40D;
        string rows = string.Concat(Enumerable.Range(0, 3).Select(row => Row(
            Cell(200D, row == 0 ? Paragraph("CELL", 240, AnchoredPicture(60D, height, 90D, 0D, "<wp:wrapNone/>", 0, "column")) : Paragraph(null, 240),
                (row == 0 ? "<w:vMerge w:val=\"restart\"/>" : "<w:vMerge/>") + $"<w:vAlign w:val=\"{alignment}\"/>") +
            Cell(200D, Paragraph("SIDE" + row, 240)), rowHeight)));
        using PdfPigDocument pdf = Render(Paragraph("TOP", 240) + Table(400D, rows) + Paragraph("END", 240));
        var page = pdf.GetPage(1);
        var picture = Assert.Single(page.GetImages()).BoundingBox;
        double cellTop = Assert.Single(page.GetWords(), word => word.Text == "SIDE0").BoundingBox.Top;
        Assert.InRange(cellTop - picture.Top - share * (3D * rowHeight - height), -4D, 0D);
        double textTop = Assert.Single(page.GetWords(), word => word.Text == "CELL").BoundingBox.Top;
        Assert.InRange(picture.Top - textTop, 0D, 4D);
    }

    // Word draws a picture that is behind the text below the shading of its cell, and one in front above it.
    [Theory]
    [InlineData(1, true)]
    [InlineData(0, false)]
    public void SaveAsPdf_PictureAnchoredInAShadedCellKeepsItsPlaceInTheOrder(int behind, bool belowShading) {
        string cell = Cell(200D, Paragraph("CELL", 240, AnchoredPicture(60D, 20D, 0D, 0D, "<wp:wrapNone/>", behind, "column")),
            "<w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"FFFF00\"/>");
        using PdfPigDocument pdf = Render(Paragraph("TOP", 240) + Table(200D, Row(cell, 60D)) + Paragraph("END", 240));
        var operations = pdf.GetPage(1).Operations.ToList();
        int picture = operations.FindIndex(operation => operation is InvokeNamedXObject);
        int shading = operations.FindIndex(operation => operation is SetNonStrokeColorDeviceRgb { R: 1D, G: 1D, B: 0D });
        Assert.True(picture >= 0 && shading >= 0);
        Assert.Equal(belowShading, picture < shading);
    }

    // The reading direction that is the default leaves the picture at its anchor.
    [Fact]
    public void SaveAsPdf_PictureAnchoredInACellWithTheDefaultTextDirectionTakesNoRoom() {
        string Rows(string? picture) => Paragraph("TOP", 240) + Table(200D, Row(Cell(200D, Paragraph("CELL", 240, picture),
            "<w:textDirection w:val=\"lrTb\"/>"))) + Paragraph("END", 240);
        using PdfPigDocument with = Render(Rows(AnchoredPicture(60D, 40D, 90D, 10D, "<wp:wrapNone/>", 0, "column")));
        using PdfPigDocument without = Render(Rows(null));
        Assert.Single(with.GetPage(1).GetImages());
        Assert.Equal(Baseline(without, "END"), Baseline(with, "END"), 0.1D);
    }

    // In a tagged PDF the picture's description belongs to its cell, also when the cell has no text.
    [Theory]
    [InlineData("CELL", 0)]
    [InlineData("CELL", 1)]
    [InlineData(null, 0)]
    public void SaveAsPdf_PictureAnchoredInACellIsAFigureOfItsCellInATaggedPdf(string? text, int behind) {
        string picture = AnchoredPicture(60D, 20D, 60D, 6D, "<wp:wrapNone/>", behind, "column")
            .Replace("<wp:docPr ", "<wp:docPr descr=\"Company logo\" ");
        using WordDocument document = Load(Table(200D, Row(Cell(200D, Paragraph(text, 240, picture)), 40D)) + Paragraph("END", 240));
        byte[] bytes = document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false, PdfOptions = new PdfCreateOptions { TaggedStructureMode = PdfTaggedStructureMode.CatalogMarkers }
        }).ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

        // The first row of the table is its header.
        IReadOnlyList<PdfStructureElementInfo> elements = PdfInspector.Inspect(bytes).TaggedContent!.StructureElements;
        PdfStructureElementInfo figure = Assert.Single(elements, element => element.StructureType == "Figure");
        Assert.Equal("Company logo", figure.AlternateText);
        Assert.Equal(1, figure.MarkedContentReferenceCount);
        Assert.Equal("TH", Assert.Single(elements, element => element.ObjectNumber == figure.ParentObjectNumber).StructureType);
    }

    // The anchor belongs to a paragraph of the text box, so the picture's offsets do not start at the cell.
    [Fact]
    public void SaveAsPdf_PictureAnchoredInATextBoxOfACellStaysInTheCellFlow() {
        string picture = AnchoredPicture(60D, 20D, 30D, 6D, "<wp:wrapNone/>", 0, "column");
        string box = "<w:r><w:pict><v:shape xmlns:v=\"urn:schemas-microsoft-com:vml\" style=\"width:120pt;height:40pt\"><v:textbox><w:txbxContent>"
            + Paragraph("BOX", 240, picture) + "</w:txbxContent></v:textbox></v:shape></w:pict></w:r>";
        double Left(string content) {
            using PdfPigDocument pdf = Render(Table(200D, Row(Cell(200D, Paragraph("CELL", 240, content)), 60D)));
            return Assert.Single(pdf.GetPage(1).GetImages()).BoundingBox.Left;
        }

        Assert.Equal(30D, Left(picture) - Left(box), 1);
    }

    // Word places a picture anchored in a later paragraph of a cell from the cell's edge too.
    [Fact]
    public void SaveAsPdf_PictureAnchoredAfterAContentControlOfACellKeepsItsPosition() {
        string picture = Paragraph("CELL", 240, AnchoredPicture(60D, 20D, 30D, 6D, "<wp:wrapNone/>", 0, "column"));
        double Left(string content) {
            using PdfPigDocument pdf = Render(Table(200D, Row(Cell(200D, content), 60D)));
            return Assert.Single(pdf.GetPage(1).GetImages()).BoundingBox.Left;
        }

        Assert.Equal(Left(picture), Left("<w:sdt><w:sdtContent>" + Paragraph("FIRST", 240) + "</w:sdtContent></w:sdt>" + picture), 1);
    }

    // A picture that rises above its own paragraph takes room from the lines of the paragraph before it as well.
    // Going around it can move the picture in turn, which depends on how full the last line is.
    [Theory]
    [InlineData(36)]
    [InlineData(38)]
    [InlineData(40)]
    [InlineData(42)]
    [InlineData(44)]
    [InlineData(46)]
    public void SaveAsPdf_CellTextGoesAroundAPictureThatRisesFromALaterParagraph(int count) {
        string picture = AnchoredPicture(60D, 30D, 0D, -30D, "<wp:wrapSquare wrapText=\"bothSides\"/>", 0, "column");
        string words = string.Join(" ", Enumerable.Range(10, count).Select(number => "word" + number));
        using PdfPigDocument pdf = Render(Table(200D, Row(Cell(200D, Paragraph(words, 240) + Paragraph("ANCHOR", 240, picture)))) + Paragraph("END", 240));

        var image = Assert.Single(pdf.GetPage(1).GetImages()).BoundingBox;
        var text = pdf.GetPage(1).GetWords().Where(word => word.Text.StartsWith("word", StringComparison.Ordinal)).ToArray();
        Assert.Equal(count, text.Length);
        Assert.DoesNotContain(text, word => word.BoundingBox.Left < image.Right - 0.5D && word.BoundingBox.Top > image.Bottom + 0.5D && word.BoundingBox.Bottom < image.Top - 0.5D);
        Assert.Contains(text, word => word.BoundingBox.Left > image.Right && word.BoundingBox.Bottom < image.Top && word.BoundingBox.Top > image.Bottom);
    }
}
