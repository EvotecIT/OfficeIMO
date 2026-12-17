using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public partial class PdfDocumentVisualQualityTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Paragraph_ExactLineRejectsAdvanceTallerThanContentArea(bool columns) {
        var options = new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(300), global::OfficeIMO.OfficeLength.Points(300)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(72), Right = global::OfficeIMO.OfficeLength.Points(72), Top = global::OfficeIMO.OfficeLength.Points(72), Bottom = global::OfficeIMO.OfficeLength.Points(72) }
            }
        };
        var document = PdfDocument.Create(options);
        var style = new PdfParagraphStyle { LineSpacing = OfficeLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(200)) };
        if (columns) document.Columns(flow => flow.Paragraph(p => p.AddText("A"), style: style));
        else document.Paragraph(p => p.AddText("A"), style: style);
        var exception = Assert.Throws<ArgumentException>(() => document.ToBytes());
        Assert.Contains("Paragraph line height exceeds the available page content height.", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void Paragraph_KeepTogetherRejectsContentTallerThanContentArea() {
        var options = new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(320), global::OfficeIMO.OfficeLength.Points(170)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
            },
            DefaultFont = PdfStandardFont.Helvetica,
            DefaultFontSize = global::OfficeIMO.OfficeLength.Points(9)
        };
        string longText = string.Join(" ", Enumerable.Range(1, 180).Select(i => "paragraph" + i.ToString("000")));

        var exception = Assert.Throws<ArgumentException>(() =>
            PdfDocument.Create(options)
                .Paragraph(p => p.AddText(longText), style: new PdfParagraphStyle {
                    KeepTogether = true
                })
                .ToBytes());

        Assert.Contains("Paragraph height exceeds the available page content height.", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void List_KeepTogetherRejectsContentTallerThanContentArea() {
        var options = new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(320), global::OfficeIMO.OfficeLength.Points(170)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
            },
            DefaultFont = PdfStandardFont.Helvetica,
            DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
        };

        var exception = Assert.Throws<ArgumentException>(() =>
            PdfDocument.Create(options)
                .Bullets(Enumerable.Range(1, 14).Select(i => "Keep list item " + i.ToString("00")), style: new PdfListStyle {
                    KeepTogether = true
                })
                .ToBytes());

        Assert.Contains("List height exceeds the available page content height.", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void PanelParagraph_SplitsContentTallerThanContentAreaWhenAllowed() {
        var options = new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(320), global::OfficeIMO.OfficeLength.Points(170)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
            },
            DefaultFont = PdfStandardFont.Helvetica,
            DefaultFontSize = global::OfficeIMO.OfficeLength.Points(9)
        };
        string longText = string.Join(" ", Enumerable.Range(1, 180).Select(i => "panel" + i.ToString("000")));

        byte[] bytes = PdfDocument.Create(options)
            .PanelParagraph(p => p.AddText(longText), new PdfPanelStyle {
                KeepTogether = false,
                Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(6), global::OfficeIMO.OfficeLength.Points(8), global::OfficeIMO.OfficeLength.Points(6), global::OfficeIMO.OfficeLength.Points(8))})
            .ToBytes();

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        Assert.True(pdf.NumberOfPages > 1);
    }



}
