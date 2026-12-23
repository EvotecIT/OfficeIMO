using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using OfficeIMO.Drawing;

namespace OfficeIMO.Tests;

public partial class Word {
    // A floating shape in a header, such as a rule under it, sits on its own anchor and takes no space in the
    // header, so the header's text keeps its paragraph indent and its line.
    [Theory]
    [InlineData(2)]
    [InlineData(0)]
    public void SaveAsPdf_FloatingShapeInAHeaderKeepsTheHeaderTextLayout(int height) {
        using WordDocument document = WordDocument.Create();
        _ = document.PageSetup.Header;
        WordHeader header = RequireSectionHeader(document, 0, HeaderFooterValues.Default);
        WordParagraph address = header.AddParagraph("ADDRESS");
        address.IndentStart = OfficeIMO.OfficeLength.Points(216);
        WordParagraph rule = header.AddParagraph();
        rule.AddShape(OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(300), OfficeIMO.OfficeLength.Points(2), new WordShapeOptions { Left = OfficeIMO.OfficeLength.Points(72), Top = OfficeIMO.OfficeLength.Points(60) });
        rule.Edit(xml => {
            DW.Anchor anchor = xml.Descendants<DW.Anchor>().Single();
            anchor.RemoveAllChildren<DW.WrapSquare>();
            if (anchor.GetFirstChild<DW.WrapNone>() == null) anchor.AddChild(new DW.WrapNone(), true);
            anchor.Extent!.Cy = height * 12700L;
        });
        document.AddParagraph("BODY");

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
        var page = pdf.GetPage(1);
        var text = Assert.Single(page.GetWords(), word => word.Text == "ADDRESS").BoundingBox;
        Assert.Equal(72D + 216D, text.Left, 1);
    }

    // A floating header shape whose position the PDF layout cannot resolve, such as one placed from a character,
    // keeps the established header projection: it never pushes the text after it down by its own height.
    [Fact]
    public void SaveAsPdf_CharacterPlacedHeaderShapeTakesNoHeaderSpace() {
        double plain = HeaderTextTopAfterShape(withShape: false);
        double shaped = HeaderTextTopAfterShape(withShape: true);
        Assert.True(shaped >= plain - 0.1D, $"The shape pushed the header text from {plain} down to {shaped}.");
    }

    private static double HeaderTextTopAfterShape(bool withShape) {
        using WordDocument document = WordDocument.Create();
        _ = document.PageSetup.Header;
        WordHeader header = RequireSectionHeader(document, 0, HeaderFooterValues.Default);
        WordParagraph holder = header.AddParagraph();
        if (withShape) {
            holder.AddShape(OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(200), OfficeIMO.OfficeLength.Points(60), new WordShapeOptions { Left = OfficeIMO.OfficeLength.Points(72), Top = OfficeIMO.OfficeLength.Points(0) });
            holder.Edit(xml => {
                DW.Anchor anchor = xml.Descendants<DW.Anchor>().Single();
                anchor.RemoveAllChildren<DW.WrapSquare>();
                if (anchor.GetFirstChild<DW.WrapNone>() == null) anchor.AddChild(new DW.WrapNone(), true);
                anchor.HorizontalPosition!.RelativeFrom = DW.HorizontalRelativePositionValues.Character;
            });
        }
        header.AddParagraph("ADDRESS");
        document.AddParagraph("BODY");

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
        return Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "ADDRESS").BoundingBox.Top;
    }
}
