using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    // A paragraph that finds no room beside a floating table starts below the table with its spacing before.
    [Fact]
    public void SaveAsPdf_ParagraphBelowAFloatingTableKeepsItsSpacingBefore() {
        Assert.Equal(24D, ParagraphBelowFloatingTable("0") - ParagraphBelowFloatingTable("480"), 1);
    }

    private static double ParagraphBelowFloatingTable(string before) {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("FIRST");
        WordTable table = document.AddTable(1, 1);
        table.Rows[0].Cells[0].Paragraphs[0].SetText("CELL");
        table.Edit(xml => {
            xml.GetFirstChild<W.TableProperties>()!.TableWidth = new W.TableWidth { Width = "9360", Type = W.TableWidthUnitValues.Dxa };
            xml.GetFirstChild<W.TableProperties>()!.TablePositionProperties = new W.TablePositionProperties {
                LeftFromText = 180, RightFromText = 180, VerticalAnchor = W.VerticalAnchorValues.Text, HorizontalAnchor = W.HorizontalAnchorValues.Margin, TablePositionY = 1
            };
            xml.GetFirstChild<W.TableRow>()!.TableRowProperties = new W.TableRowProperties(new W.TableRowHeight { Val = 1600U, HeightType = W.HeightRuleValues.Exact });
        });
        document.AddParagraph("BELOW").Edit(p => p.ParagraphProperties = new W.ParagraphProperties(new W.SpacingBetweenLines { Before = before, After = "0" }));

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
        return pdf.GetPage(1).GetWords().Single(word => word.Text == "BELOW").Letters[0].StartBaseLine.Y;
    }
}
