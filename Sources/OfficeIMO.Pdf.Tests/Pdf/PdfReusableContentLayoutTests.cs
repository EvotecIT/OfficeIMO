using OfficeIMO.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfReusableContentLayoutTests {
    [Fact]
    public void NoLossGuardRequiresSuccessfulOutput() {
        var failure = new IOException("Output unavailable");
        var result = PdfSaveResult.FromFailure("report.pdf", failure);
        var exception = Assert.ThrowsAny<InvalidOperationException>(() => result.ThrowIfLoss());
        Assert.Same(failure, exception.InnerException);
        var successful = PdfSaveResult.FromSuccess("report.pdf", 120);
        successful.ThrowIfLoss();
    }

    private static PdfCreateOptions Options() => new PdfCreateOptions {
        PageSetup = {
            Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(300), global::OfficeIMO.OfficeLength.Points(220)),
            Margins = { Left = global::OfficeIMO.OfficeLength.Points(20), Right = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Bottom = global::OfficeIMO.OfficeLength.Points(20) }
        },
        DefaultFont = PdfStandardFont.Helvetica, DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
    };

    [Fact]
    public void IncrementalContentAndCallbackContentShareOneDocument() {
        var document = PdfDocument.Create(Options());
        document.Content.Paragraph("Before");
        document.Content.Column(content => content.Paragraph("Middle"));
        document.Content.Paragraph("After");
        string text = PdfReadDocument.Open(document.ToBytes()).ExtractText();
        Assert.True(text.IndexOf("Before", StringComparison.Ordinal) < text.IndexOf("Middle", StringComparison.Ordinal));
        Assert.True(text.IndexOf("Middle", StringComparison.Ordinal) < text.IndexOf("After", StringComparison.Ordinal));
    }

    [Fact]
    public void AutomaticWidthUsesWidestExplicitLine() {
        double Render(bool separateParagraphs) {
            var document = PdfDocument.Create(Options());
            document.Content.Row(row => row.Gap(global::OfficeIMO.OfficeLength.Points(10)).AutoColumn(column => {
                if (separateParagraphs) {
                    for (int i = 0; i < 3; i++) column.Paragraph("ABCDEFGHIJKLMNO");
                } else {
                    column.Paragraph(p => {
                        p.AddText("ABCDEFGHIJKLMNO");
                        p.AddLineBreak();
                        p.AddText("ABCDEFGHIJKLMNO");
                        p.AddLineBreak();
                        p.AddText("ABCDEFGHIJKLMNO");
                    });
                }
            }).RelativeColumn(column => column.Paragraph("Relative")));
            using var parsed = PdfPigDocument.Open(document.ToBytes());
            return parsed.GetPage(1).GetWords().Single(word => word.Text == "Relative").BoundingBox.Left;
        }
        Assert.Equal(Render(true), Render(false), 3);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AutomaticWidthUsesRegisteredFamilyForStyledRuns(bool boldItalic) {
        const string familyName = "Auto Width Fixture";
        var options = Options();
        byte[] font = OfficeIMO.TestAssets.ManagedTextShapingTestAssets.CreateFont('W', ' ');
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily(familyName, font, font, font, font));
        var document = PdfDocument.Create(options);
        document.Content.Row(row => row.Gap(global::OfficeIMO.OfficeLength.Points(10))
            .AutoColumn(column => column.Paragraph(p => p.AddText("WWWW").Bold(boldItalic).Italic(boldItalic).FontFamily(familyName)))
            .RelativeColumn(column => column.Paragraph("Relative")));
        using var parsed = PdfPigDocument.Open(document.ToBytes());
        // The fixture face has a 500-unit advance at 1000 units per em.
        Assert.Equal(50D, parsed.GetPage(1).GetWords().Single(word => word.Text == "Relative").BoundingBox.Left, 2);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void PercentageColumnsUseLiteralShareWithOrWithoutRelativeColumns(bool withRelative) {
        var document = PdfDocument.Create(Options());
        document.Content.Row(row => {
            row.Gap(global::OfficeIMO.OfficeLength.Points(0)).PercentColumn(30, column => column.Paragraph("First"))
                .PercentColumn(20, column => column.Paragraph("Second"));
            if (withRelative) row.RelativeColumn(column => column.Paragraph("Third"));
        });
        using var parsed = PdfPigDocument.Open(document.ToBytes());
        Assert.Equal(98D, parsed.GetPage(1).GetWords().Single(word => word.Text == "Second").BoundingBox.Left, 2);
    }

    [Fact]
    public void ComponentInDecoratedSemanticRowPreservesEveryPageAndCapture() {
        var capture = new PdfLayoutPositionCapture();
        var document = PdfDocument.Create(Options());
        document.Content.Row(row => row.Gap(global::OfficeIMO.OfficeLength.Points(10))
            .RelativeColumn(column => column.Panel(panel => panel.Semantic(PdfSemanticRole.Section,
                semantic => semantic.Component(new LinesComponent(), capture: capture)),
                new PdfPanelStyle { Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(8), global::OfficeIMO.OfficeLength.Points(5), global::OfficeIMO.OfficeLength.Points(8), global::OfficeIMO.OfficeLength.Points(5)), Background = global::OfficeIMO.OfficeColor.FromRgb(240, 245, 250) }))
            .RelativeColumn(column => column.Paragraph("Adjacent")));
        byte[] bytes = document.ToBytes();
        using var parsed = PdfPigDocument.Open(bytes);
        Assert.True(parsed.NumberOfPages > 1);
        string text = PdfReadDocument.Open(bytes).ExtractText();
        for (int index = 0; index < 30; index++) Assert.Contains("Line" + index.ToString("D2"), text);
        Assert.Equal(parsed.NumberOfPages, capture.Regions.Select(region => region.PageNumber).Distinct().Count());
        Assert.All(capture.Regions, region => {
            Assert.Equal(28D, region.X.ToPoints(), 2);
            Assert.InRange(region.Y.ToPoints(), 20D, 200D);
            Assert.True(region.Height.ToPoints() > 0D);
        });
    }

    [Fact]
    public void RowPanelPreservesTableAndForm() {
        var document = PdfDocument.Create(Options());
        document.Content.Row(row => row.RelativeColumn(column => column.Panel(panel => panel
            .Table(new[] { new[] { "Name", "Value" }, new[] { "Item", "42" } })
            .TextField("answer"))));
        byte[] bytes = document.ToBytes();
        Assert.Contains("answer", PdfInspector.Inspect(bytes).FormFieldsByName.Keys);
        using var parsed = PdfPigDocument.Open(bytes);
        var words = parsed.GetPage(1).GetWords().ToArray();
        Assert.True(words.Single(word => word.Text == "Value").BoundingBox.Left > words.Single(word => word.Text == "Name").BoundingBox.Left + 30D);
    }

    [Fact]
    public void OversizedKeepTogetherComponentInRowFailsPromptly() {
        var document = PdfDocument.Create(Options());
        document.Content.Row(row => row.RelativeColumn(column => column.Component(new LinesComponent(),
            new PdfFlowOptions { KeepTogether = true })));
        Assert.Throws<ArgumentException>(() => document.ToBytes());
    }

    private sealed class LinesComponent : IPdfComponent {
        public void Compose(PdfContentBuilder content) {
            for (int index = 0; index < 30; index++) content.Paragraph("Line" + index.ToString("D2"));
        }
    }

    [Fact]
    public void PaddedRowPanelRepeatsTableHeadersOnEveryContinuationPage() {
        var rows = new List<string[]> { new[] { "Header", "Value" } };
        for (int index = 0; index < 30; index++) rows.Add(new[] { "Entry" + index, "42" });
        var document = PdfDocument.Create(Options());
        document.Content.Row(row => row.RelativeColumn(column => column.Panel(panel =>
            panel.Table(rows, new PdfTableOptions { Style = new PdfTableStyle { HeaderRowCount = 1, RepeatHeaderRowCount = 1 } }),
            new PdfPanelStyle { Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(6), global::OfficeIMO.OfficeLength.Points(10), global::OfficeIMO.OfficeLength.Points(6), global::OfficeIMO.OfficeLength.Points(10))})));
        using var parsed = PdfPigDocument.Open(document.ToBytes());
        Assert.True(parsed.NumberOfPages > 1);
        foreach (var page in parsed.GetPages()) Assert.Contains("Header", page.Text);
    }

    [Fact]
    public void RowKeepTogetherIncludesFirstChildSpacingAfterPadding() {
        var document = PdfDocument.Create(Options());
        document.Content.Row(row => row.RelativeColumn(column => column.Panel(panel =>
            panel.Paragraph(p => {
                for (int i = 0; i < 6; i++) {
                    if (i > 0) p.AddLineBreak();
                    p.AddText("Line");
                }
            }, style: new PdfParagraphStyle { SpacingBefore = global::OfficeIMO.OfficeLength.Points(100), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0) }),
            new PdfPanelStyle { Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(6), global::OfficeIMO.OfficeLength.Points(10), global::OfficeIMO.OfficeLength.Points(6), global::OfficeIMO.OfficeLength.Points(10)), KeepTogether = true })));
        Assert.Throws<ArgumentException>(() => document.ToBytes());
    }
}
