using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void SaveAsPdf_EmptyParagraphUsesVisibleMarkAndIgnoresHiddenRunSize(bool nativeDoc, bool table) {
        double baseline = EmptyMarkGap(nativeDoc, table, "none");
        foreach (string kind in new[] { "empty", "hidden-default", "hidden-large", "hidden-mark", "hidden-style", "visible-mark-style" }) {
            double expected = baseline * (kind is "hidden-mark" or "hidden-style" ? 1D : 2D);
            double actual = EmptyMarkGap(nativeDoc, table, kind);
            Assert.True(Math.Abs(expected - actual) < 0.01D, $"{kind}: expected {expected}, actual {actual}");
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_HiddenEmptyMarkAfterTableDoesNotRetainItsAfterSpacing(bool nativeDoc) {
        double baseline = EmptyMarkGap(nativeDoc, false, "none", followingTable: true);
        double hidden = EmptyMarkGap(nativeDoc, false, "hidden-mark", followingTable: true, spacingAfter: 20);
        Assert.Equal(baseline, hidden, 3);
        double visible = EmptyMarkGap(nativeDoc, false, "visible-mark-style", followingTable: true);
        double visibleSpaced = EmptyMarkGap(nativeDoc, false, "visible-mark-style", followingTable: true, spacingAfter: 20);
        Assert.Equal(20D, visibleSpaced - visible, 3);
    }

    [Fact]
    public void SaveAsPdf_EmptyRightToLeftParagraphTakesTheComplexScriptSize() {
        double small = Gap(false, "20", "60"), large = Gap(false, "60", "60"), rightToLeft = Gap(true, "20", "60");
        Assert.True(large - small > 20D);
        Assert.Equal(large, rightToLeft, 3);

        static double Gap(bool bidi, string size, string complexScriptSize) {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph("A");
            WordParagraph blank = document.AddParagraph();
            blank.Edit(p => {
                p.RemoveAllChildren<W.Run>();
                p.ParagraphProperties = new W.ParagraphProperties(new W.BiDi { Val = bidi }, new W.ParagraphMarkRunProperties(
                    new W.FontSize { Val = size }, new W.FontSizeComplexScript { Val = complexScriptSize }));
            });
            document.AddParagraph("B");
            using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
                IncludePageNumbers = false, UseExactPlacement = true,
                PdfOptions = { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() }
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
            var letters = pdf.GetPage(1).Letters;
            return Assert.Single(letters, letter => letter.Value == "A").StartBaseLine.Y -
                Assert.Single(letters, letter => letter.Value == "B").StartBaseLine.Y;
        }
    }

    private static double EmptyMarkGap(bool nativeDoc, bool table, string kind, bool followingTable = false, double spacingAfter = 0D) {
        using WordDocument source = WordDocument.Create();
        WordPartXml.EditStyles(source, styles => {
            W.Style normal = styles.Elements<W.Style>().Single(s => s.StyleId?.Value == "Normal");
            normal.StyleRunProperties = new W.StyleRunProperties(
                new W.RunFonts { Ascii = "Arial", HighAnsi = "Arial", EastAsia = "Arial", ComplexScript = "Arial" },
                new W.FontSize { Val = "24" }, new W.FontSizeComplexScript { Val = "24" });
            normal.StyleParagraphProperties = new W.StyleParagraphProperties(new W.SpacingBetweenLines {
                Before = "0", After = "0", Line = "240", LineRule = W.LineSpacingRuleValues.Auto
            });
            styles.Append(new W.Style {
                StyleId = "HiddenBlank", Type = W.StyleValues.Paragraph, CustomStyle = true,
                StyleName = new W.StyleName { Val = "Hidden Blank" }, BasedOn = new W.BasedOn { Val = "Normal" },
                StyleRunProperties = new W.StyleRunProperties(new W.Vanish())
            });
        });
        WordTableCell? cell = table ? source.AddTable(1, 1, WordTableStyle.TableGrid).Rows[0].Cells[0] : null;
        if (followingTable) source.AddTable(1, 1, WordTableStyle.TableGrid).Rows[0].Cells[0].AddParagraph("A", removeExistingParagraphs: true);
        else if (cell == null) source.AddParagraph("A"); else cell.AddParagraph("A", removeExistingParagraphs: true);
        if (kind != "none") {
            WordParagraph blank = cell == null ? source.AddParagraph() : cell.AddParagraph();
            blank.Edit(p => p.RemoveAllChildren<W.Run>());
            if (kind != "empty") {
                var run = new W.Run(new W.Text("SECRET"));
                if (!kind.EndsWith("style", StringComparison.Ordinal)) run.RunProperties = new W.RunProperties(new W.Vanish());
                if (kind == "hidden-large") run.RunProperties!.FontSize = new W.FontSize { Val = "96" };
                blank.Edit(p => p.Append(run));
            }
            if (kind.EndsWith("style", StringComparison.Ordinal)) blank.StyleId("HiddenBlank");
            if (kind is "hidden-mark" or "visible-mark-style") {
                blank.Edit(p => {
                    p.ParagraphProperties ??= new W.ParagraphProperties();
                    p.ParagraphProperties.ParagraphMarkRunProperties = new W.ParagraphMarkRunProperties(
                        new W.Vanish { Val = kind == "hidden-mark" });
                });
            }
            if (spacingAfter > 0D) blank.SpacingAfter = global::OfficeIMO.OfficeLength.Points(spacingAfter);
        }
        if (cell == null) source.AddParagraph("B"); else cell.AddParagraph("B");
        using WordDocument document = WordDocument.Load(new MemoryStream(source.ToBytes(nativeDoc ? WordFileFormat.Doc : WordFileFormat.Docx)));
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() }
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var letters = pdf.GetPage(1).Letters;
        Assert.DoesNotContain("SECRET", pdf.GetPage(1).Text);
        return Assert.Single(letters, letter => letter.Value == "A").StartBaseLine.Y -
            Assert.Single(letters, letter => letter.Value == "B").StartBaseLine.Y;
    }
}
