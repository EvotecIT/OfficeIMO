using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using DocumentFormat.OpenXml.Wordprocessing;
using PdfCore = OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData(720)]
    [InlineData(6400)]
    public void SaveAsPdf_PositionOffsetDoesNotReserveTableWidth(int offset) {
        using var document = WordDocument.Create();
        var table = document.AddTable(1, 2);
        table.Rows[0].Cells[0].Paragraphs[0].Text = "left";
        table.Rows[0].Cells[1].Paragraphs[0].Text = "right";
        table.Edit(xml => xml.TableProperties!.TablePositionProperties = new TablePositionProperties {
            HorizontalAnchor = HorizontalAnchorValues.Margin, VerticalAnchor = VerticalAnchorValues.Text,
            TablePositionX = 0
        });
        var options = new WordPdfExportOptions { IncludePageNumbers = false,
            PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(400),OfficeIMO.OfficeLength.Points(500)), Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(40)) };
        using var baseline = PdfPigDocument.Open(document.ConvertToPdfWithEvidence(options).Value.ToBytes());
        table.Edit(xml => xml.TableProperties!.TablePositionProperties!.TablePositionX = offset);
        using var shifted = PdfPigDocument.Open(document.ConvertToPdfWithEvidence(options).ToBytes());
        double ColumnGap(PdfPigDocument pdf) {
            var words = pdf.GetPage(1).GetWords().ToArray();
            return words.Single(w => w.Text == "right").BoundingBox.Left - words.Single(w => w.Text == "left").BoundingBox.Left;
        }
        Assert.Equal(ColumnGap(baseline), ColumnGap(shifted), 3);
    }

    [Theory]
    [InlineData("inside")]
    [InlineData("outside")]
    [InlineData("center")]
    public void SaveAsPdf_TextAnchorIgnoresRelativeVerticalAlignment(string alignment) {
        using var document = WordDocument.Create();
        var table = document.AddTable(1, 1);
        table.Rows[0].Cells[0].Paragraphs[0].Text = "floating";
        table.Edit(xml => xml.TableProperties!.TablePositionProperties = new TablePositionProperties {
            HorizontalAnchor = HorizontalAnchorValues.Margin, VerticalAnchor = VerticalAnchorValues.Text,
            TablePositionY = 1000,
            TablePositionYAlignment = alignment == "inside" ? VerticalAlignmentValues.Inside :
                alignment == "outside" ? VerticalAlignmentValues.Outside : VerticalAlignmentValues.Center
        });
        document.AddParagraph("following");
        var options = new WordPdfExportOptions { IncludePageNumbers = false,
            PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(400),OfficeIMO.OfficeLength.Points(500)), Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(40)) };
        using var aligned = PdfPigDocument.Open(document.ConvertToPdfWithEvidence(options).Value.ToBytes());
        table.Edit(xml => xml.TableProperties!.TablePositionProperties!.TablePositionYAlignment = null);
        using var absolute = PdfPigDocument.Open(document.ConvertToPdfWithEvidence(options).Value.ToBytes());
        Assert.Equal(absolute.GetPage(1).GetWords().Single(w => w.Text == "floating").BoundingBox,
            aligned.GetPage(1).GetWords().Single(w => w.Text == "floating").BoundingBox);
    }

    [Theory]
    [InlineData("inside", true)]
    [InlineData("outside", false)]
    public void SaveAsPdf_VerticalInsideOutsideMatchesPageParity(string alignment, bool oddTop) {
        using var document = WordDocument.Create();
        for (int page = 0; page < 2; page++) {
            if (page > 0) document.AddPageBreak();
            var table = document.AddTable(1, 1);
            table.Rows[0].Height = global::OfficeIMO.OfficeLength.Points(50D);
            table.Rows[0].Cells[0].Paragraphs[0].Text = page == 0 ? "odd" : "even";
            table.Edit(xml => xml.TableProperties!.TablePositionProperties = new TablePositionProperties {
                HorizontalAnchor = HorizontalAnchorValues.Margin, VerticalAnchor = VerticalAnchorValues.Margin,
                TablePositionYAlignment = alignment == "inside" ? VerticalAlignmentValues.Inside : VerticalAlignmentValues.Outside
            });
            document.AddParagraph("following");
        }
        using var pdf = PdfPigDocument.Open(document.ConvertToPdfWithEvidence(new WordPdfExportOptions {
            IncludePageNumbers = false, PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(400),OfficeIMO.OfficeLength.Points(500)), Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(40))
        }).Value.ToBytes());
        Assert.Equal(oddTop, pdf.GetPage(1).GetWords().Single(w => w.Text == "odd").BoundingBox.Top > 300);
        Assert.Equal(!oddTop, pdf.GetPage(2).GetWords().Single(w => w.Text == "even").BoundingBox.Top > 300);
    }

    [Theory]
    [InlineData(0, 500)]
    [InlineData(1400, 200)]
    public void SaveAsPdf_FullWidthFloatingTableMovesTextBelowOrToNextPage(int tableOffset, int pageHeight) {
        using var document = WordDocument.Create();
        var table = document.AddTable(1, 1);
        table.LayoutMode = WordTableLayoutMode.Fixed;
        table.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(6400) * 635)));
        table.Rows[0].Height = global::OfficeIMO.OfficeLength.Points(45D);
        table.Rows[0].Cells[0].Paragraphs[0].Text = "Floating";
        table.Edit(xml => xml.TableProperties!.TablePositionProperties = new TablePositionProperties {
            HorizontalAnchor = HorizontalAnchorValues.Margin, VerticalAnchor = VerticalAnchorValues.Text,
            TablePositionY = tableOffset, BottomFromText = 180
        });
        document.AddParagraph(string.Join(" ", Enumerable.Range(0, 40).Select(index => "word" + index)));
        var result = document.ConvertToPdfWithEvidence(new WordPdfExportOptions {
            IncludePageNumbers = false, PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(400),OfficeIMO.OfficeLength.Points(pageHeight)), Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(40))
        });
        using var pdf = PdfPigDocument.Open(result.Value.ToBytes());
        var tableWord = Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "Floating");
        var followingWords = pdf.GetPage(1).GetWords().Where(word => word.Text.StartsWith("word")).ToList();
        Assert.All(followingWords, word => Assert.True(word.BoundingBox.Top <= pageHeight - 40 - tableOffset / 20D - 45 - 9 || word.BoundingBox.Bottom >= pageHeight - 40 - tableOffset / 20D));
        Assert.Equal(40, Enumerable.Range(1, pdf.NumberOfPages).SelectMany(page => pdf.GetPage(page).GetWords()).Count(word => word.Text.StartsWith("word")));
        Assert.True(tableWord.BoundingBox.Top <= pageHeight - 40 - tableOffset / 20D);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_FloatingTableWrapsTextAndRestoresWidthBelowTable(bool leftAligned) {
        using var document = WordDocument.Create();
        var table = document.AddTable(1, 1);
        table.LayoutMode = WordTableLayoutMode.Fixed;
        table.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(2400) * 635)));
        table.Rows[0].Height = global::OfficeIMO.OfficeLength.Points(80D);
        table.Rows[0].Cells[0].Paragraphs[0].Text = "Floating";
        table.Edit(xml => xml.TableProperties!.TablePositionProperties = new TablePositionProperties {
            HorizontalAnchor = HorizontalAnchorValues.Margin,
            VerticalAnchor = VerticalAnchorValues.Text,
            TablePositionXAlignment = leftAligned ? HorizontalAlignmentValues.Left : HorizontalAlignmentValues.Right,
            LeftFromText = 180, RightFromText = 180,
            TablePositionY = -66
        });
        document.AddParagraph(string.Join(" ", Enumerable.Range(0, 100).Select(index => "word" + index)));
        var result = document.ConvertToPdfWithEvidence(new WordPdfExportOptions {
            IncludePageNumbers = false, PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(400),OfficeIMO.OfficeLength.Points(500)), Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(40))
        });
        using var pdf = PdfPigDocument.Open(result.Value.ToBytes());
        var words = pdf.GetPage(1).GetWords().ToList();
        var wrapped = words.Where(word => word.Text.StartsWith("word") && word.BoundingBox.Bottom > 380).ToList();
        Assert.NotEmpty(wrapped);
        if (leftAligned) Assert.All(wrapped, word => Assert.True(word.BoundingBox.Left >= 169));
        else Assert.All(wrapped, word => Assert.True(word.BoundingBox.Right <= 231));
        var below = words.Where(word => word.Text.StartsWith("word") && word.BoundingBox.Top < 370).ToList();
        Assert.NotEmpty(below);
        Assert.Contains(below, word => leftAligned ? word.BoundingBox.Left < 100 : word.BoundingBox.Right > 260);
        Assert.DoesNotContain(result.Report.Warnings, warning => warning.Code == "native-positioned-table-wrap-approximation");
        Assert.Equal(100, Enumerable.Range(1, pdf.NumberOfPages).SelectMany(page => pdf.GetPage(page).GetWords()).Count(word => word.Text.StartsWith("word")));
    }
}
