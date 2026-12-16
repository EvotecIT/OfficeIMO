using OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfMirroredMarginFlowTests {
    [Theory]
    [InlineData("paragraph")]
    [InlineData("table")]
    [InlineData("list")]
    [InlineData("row")]
    [InlineData("container")]
    public void MirroredMarginsFollowAutomaticFlowContinuation(string mode) {
        string[] markers = Enumerable.Range(0, 30).Select(index => "M" + index.ToString("D2")).ToArray();
        var document = PdfDocument.Create(builder => builder.Content(content => {
            switch (mode) {
                case "paragraph":
                    content.Paragraph(paragraph => paragraph.AddText(string.Join("\n", markers)));
                    break;
                case "table":
                    content.Table(markers.Select(marker => new[] { marker }), new PdfTableOptions { Style = new PdfTableStyle {
                        HeaderRowCount = 0, CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(0), CellPaddingRight = global::OfficeIMO.OfficeLength.Points(0), CellPaddingTop = global::OfficeIMO.OfficeLength.Points(2), CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(2)
                    } });
                    break;
                case "list":
                    content.List(new[] { string.Join("\n", markers) });
                    break;
                case "row":
                    content.Row(row => row
                        .PercentColumn(50, column => column.Paragraph(paragraph => paragraph.AddText(string.Join("\n", markers))))
                        .PercentColumn(50, column => column.Paragraph("RightColumn")));
                    break;
                case "container":
                    content.Element(outer => outer.Padding(new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(7), global::OfficeIMO.OfficeLength.Points(2), global::OfficeIMO.OfficeLength.Points(7), global::OfficeIMO.OfficeLength.Points(2))).Content(nested => nested.Element(inner => inner.Padding(new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(5), global::OfficeIMO.OfficeLength.Points(2), global::OfficeIMO.OfficeLength.Points(5), global::OfficeIMO.OfficeLength.Points(2))).Content(body => {
                        foreach (string marker in markers) body.Paragraph(marker);
                    }))));
                    content.Paragraph("AfterContainer");
                    break;
            }
        }), MirroredOptions());

        using var pdf = PdfPigDocument.Open(document.ToBytes());
        Assert.True(pdf.NumberOfPages >= 2);
        double offset = FindMarkerX(pdf.GetPage(1), "M00")!.Value - 40;
        int seen = 0;
        for (int pageNumber = 1; pageNumber <= pdf.NumberOfPages; pageNumber++) {
            var page = pdf.GetPage(pageNumber);
            double margin = pageNumber % 2 == 0 ? 70 : 40;
            foreach (string marker in markers) {
                double? markerX = FindMarkerX(page, marker);
                if (markerX.HasValue) {
                    Assert.Equal(margin + offset, markerX.Value, 3);
                    seen++;
                }
            }
            double? afterX = FindMarkerX(page, "AfterContainer");
            if (afterX.HasValue) Assert.Equal(margin, afterX.Value, 3);
        }
        Assert.Equal(markers.Length, seen);
    }

    [Fact]
    public void MirroredMarginCloneRetainsParityWithoutChangingItsSourceMargins() {
        var options = MirroredOptions();
        options.PageNumberStart = 2;
        var document = PdfDocument.Create(builder => builder.Content(content =>
            content.Paragraph("EvenFirst").PageBreak().Paragraph("OddSecond")), options.Clone());
        using var pdf = PdfPigDocument.Open(document.ToBytes());
        Assert.Equal(70, pdf.GetPage(1).GetWords().Single().BoundingBox.Left, 3);
        Assert.Equal(40, pdf.GetPage(2).GetWords().Single().BoundingBox.Left, 3);
        Assert.Equal(40, options.PageSetup.Margins.Left.ToPoints());
        Assert.Equal(70, options.PageSetup.Margins.Right.ToPoints());
    }

    [Fact]
    public void MirroredMarginsFollowNumberingAcrossSectionsAndRestarts() {
        var document = PdfDocument.Create(builder => builder
            .Section(page => page.MirrorMargins().Content(content => content.Paragraph("A").PageBreak().Paragraph("B")))
            .Section(page => page.MirrorMargins().Content(content => content.Paragraph("C")))
            .Section(page => page.MirrorMargins().PageNumberStart(2).Content(content => content.Paragraph("D").PageBreak().Paragraph("E")))
            .Content(content => content.Paragraph("Tail")), MirroredOptions());
        using var pdf = PdfPigDocument.Open(document.ToBytes());
        Assert.Equal(6, pdf.NumberOfPages);
        double[] expected = { 40, 70, 40, 70, 40, 70 };
        string[] markers = { "A", "B", "C", "D", "E", "Tail" };
        for (int index = 0; index < markers.Length; index++)
            Assert.Equal(expected[index], FindMarkerX(pdf.GetPage(index + 1), markers[index])!.Value, 3);
    }

    [Fact]
    public void MirroredMarginsUseVisibleParityAfterASectionPaddingPage() {
        var options = MirroredOptions();
        options.PageStartParity = PdfPageParity.Odd;
        var document = PdfDocument.Create(builder => builder
            .Section(page => page.Content(content => content.Paragraph("First")))
            .Section(page => page.PageNumberStart(2).Content(content => content.Paragraph("EvenNumber"))), options);
        using var pdf = PdfPigDocument.Open(document.ToBytes());
        Assert.Equal(3, pdf.NumberOfPages);
        Assert.Empty(pdf.GetPage(2).Letters);
        Assert.Equal(70, FindMarkerX(pdf.GetPage(3), "EvenNumber")!.Value, 3);
    }

    [Fact]
    public void MirroredMarginsPreserveAbsoluteCanvasCoordinates() {
        var document = PdfDocument.Create(builder => builder.Content(content => content
            .Paragraph("First").PageBreak().Paragraph("Flow")
            .Canvas(canvas => canvas.Text("Canvas", global::OfficeIMO.OfficeLength.Points(15), global::OfficeIMO.OfficeLength.Points(60), global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(20)))), MirroredOptions());
        using var pdf = PdfPigDocument.Open(document.ToBytes());
        Assert.Equal(70, FindMarkerX(pdf.GetPage(2), "Flow")!.Value, 3);
        Assert.Equal(15, FindMarkerX(pdf.GetPage(2), "Canvas")!.Value, 3);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void MirroredMarginsFollowKeepTogetherMoves(bool table) {
        var document = PdfDocument.Create(builder => builder.Content(content => {
            content.Paragraph("Seed").Spacer(global::OfficeIMO.OfficeLength.Points(130));
            if (table) content.Table(new[] { new[] { "Moved" }, new[] { "Together" } },
                new PdfTableOptions { Style = new PdfTableStyle { HeaderRowCount = 0, CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(0), CellPaddingRight = global::OfficeIMO.OfficeLength.Points(0), KeepTogether = true } });
            else content.Paragraph("Moved\nTogether", style: new PdfParagraphStyle { KeepTogether = true });
        }), MirroredOptions());
        using var pdf = PdfPigDocument.Open(document.ToBytes());
        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Equal(70, FindMarkerX(pdf.GetPage(2), "Moved")!.Value, 3);
    }

    [Theory]
    [InlineData("text")]
    [InlineData("checkbox")]
    [InlineData("choice")]
    [InlineData("radio")]
    public void MirroredMarginsMoveFlowFormWidgetRectanglesWithTheirPage(string kind) {
        var document = PdfDocument.Create(builder => builder.Content(content => {
            content.Paragraph("Seed").Spacer(global::OfficeIMO.OfficeLength.Points(130));
            switch (kind) {
                case "text": content.TextField("Field", width: global::OfficeIMO.OfficeLength.Points(80)); break;
                case "checkbox": content.CheckBox("Field"); break;
                case "choice": content.ChoiceField("Field", new[] { "A" }, width: global::OfficeIMO.OfficeLength.Points(80)); break;
                case "radio": content.RadioButtonGroup("Field", new[] { "A" }); break;
            }
        }), MirroredOptions());
        var widget = Assert.Single(PdfInspector.Inspect(document.ToBytes()).FormFieldsByName["Field"].Widgets);
        Assert.Equal(2, widget.PageNumber);
        Assert.Equal(70, widget.X1, 3);
    }

    private static PdfCreateOptions MirroredOptions() => new() {
        PageSetup = {
            Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(300), global::OfficeIMO.OfficeLength.Points(200)),
            Margins = { Left = global::OfficeIMO.OfficeLength.Points(40), Right = global::OfficeIMO.OfficeLength.Points(70), Top = global::OfficeIMO.OfficeLength.Points(20), Bottom = global::OfficeIMO.OfficeLength.Points(20) },
            MirrorMargins = true
        }, DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10), CompressContentStreams = false
    };

    private static double? FindMarkerX(UglyToad.PdfPig.Content.Page page, string marker) {
        for (int index = 0; index <= page.Letters.Count - marker.Length; index++) {
            if (string.Concat(page.Letters.Skip(index).Take(marker.Length).Select(letter => letter.Value)) == marker)
                return page.Letters[index].StartBaseLine.X;
        }
        return null;
    }
}
