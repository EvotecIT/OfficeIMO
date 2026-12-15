using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Xunit;
using OfficeIMO.Drawing;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void SaveAsPdf_ParagraphContainingOnlySpacesKeepsItsLineAdvance() {
        double ordinary = MeasureBodyBaselineGap(string.Empty, includeMiddle: false);
        double blank = MeasureBodyBaselineGap(string.Empty, includeMiddle: true);
        double spaces = MeasureBodyBaselineGap("            ", includeMiddle: true);

        Assert.InRange(blank - ordinary, 20D, 21D);
        Assert.Equal(blank, spaces, 2);

        static double MeasureBodyBaselineGap(string middle, bool includeMiddle) {
            using WordDocument source = WordDocument.Create();
            AddBodySpacingParagraph(source, "Alpha");
            if (includeMiddle) AddBodySpacingParagraph(source, middle, line: "360");
            AddBodySpacingParagraph(source, "Beta");
            return ReadBodySpacingBaselineGap(source);
        }
    }

    [Theory]
    [InlineData("480", 0D)]
    [InlineData("200", 5D)]
    public void SaveAsPdf_BottomBorderKeepsParagraphSpacingCollapse(string nextBefore, double expectedExtraSpace) {
        double withoutAfter = MeasureBorderedParagraphGap("0", nextBefore);
        double withAfter = MeasureBorderedParagraphGap("300", nextBefore);

        Assert.Equal(expectedExtraSpace, withAfter - withoutAfter, 2);

        static double MeasureBorderedParagraphGap(string after, string before) {
            using WordDocument source = WordDocument.Create();
            AddBodySpacingParagraph(source, "Alpha", after: after, bottomBorder: true);
            AddBodySpacingParagraph(source, "Beta", before: before);
            return ReadBodySpacingBaselineGap(source);
        }
    }

    [Fact]
    public void SaveAsPdf_HeaderWithAColumnRelativeFloatingGroupDrawsItAndKeepsItsParagraphLines() {
        double plain = BodyBaselineWithHeader(addGroup: false);
        double grouped = BodyBaselineWithHeader(addGroup: true);

        Assert.Equal(plain, grouped, 2);

        static double BodyBaselineWithHeader(bool addGroup) {
            using WordDocument source = WordDocument.Create();
            source.PageSetup.Margins.Top = OfficeLength.Points(72D);
            source.PageSetup.Margins.HeaderDistance = OfficeLength.Points(36D);
            AddBodySpacingParagraph(source, "Alpha");
            WordHeader story = source.PageSetup.Header;
            ClearRunningStory(story);
            for (int line = 0; line < 3; line++) {
                WordParagraph paragraph = story.AddParagraph();
                paragraph.SpacingBefore = paragraph.SpacingAfter = OfficeLength.Zero;
                paragraph.LineSpacing = OfficeLineSpacing.Exact(OfficeLength.Points(16D));
                if (!addGroup || line != 0) continue;
                paragraph.AddShapeGroup(new[] {
                    new WordShapeGroupItem(OfficePresetShapeType.Rectangle, OfficeLength.Zero, OfficeLength.Zero,
                        OfficeLength.Points(12D), OfficeLength.Points(12D)) { FillColor = OfficeColor.Red },
                    new WordShapeGroupItem(OfficePresetShapeType.Rectangle, OfficeLength.Points(12D), OfficeLength.Zero,
                        OfficeLength.Points(12D), OfficeLength.Points(12D)) { FillColor = OfficeColor.Red }
                }, OfficeLength.Points(60D), OfficeLength.Points(24D));
                paragraph.Edit(p => {
                    DW.Anchor anchor = Assert.Single(p.Descendants<DW.Anchor>());
                    anchor.HorizontalPosition!.RelativeFrom = DW.HorizontalRelativePositionValues.Column;
                    anchor.RemoveAllChildren<DW.WrapSquare>();
                    anchor.AddChild(new DW.WrapNone(), true);
                });
            }
            var result = source.ConvertToPdfWithEvidence(new WordPdfExportOptions {
                IncludePageNumbers = false,
                PdfOptions = { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() }
            });
            Assert.DoesNotContain(result.Warnings, warning => warning.Code == "native-header-footer-shape-group-unsupported");
            using var pdf = PdfPigDocument.Open(result.Value.ToBytes(new PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
            return Assert.Single(Assert.Single(pdf.GetPages()).GetWords(), word => word.Text == "Alpha").Letters[0].StartBaseLine.Y;
        }
    }

    private static void AddBodySpacingParagraph(WordDocument source, string text, string before = "0", string after = "0",
        string line = "240", bool bottomBorder = false) {
        WordParagraph paragraph = source.AddParagraph();
        paragraph.Edit(p => {
            var properties = new W.ParagraphProperties();
            if (bottomBorder) properties.Append(new W.ParagraphBorders(new W.BottomBorder {
                Val = W.BorderValues.Single, Size = 8U, Space = 4U, Color = "000000"
            }));
            properties.Append(new W.SpacingBetweenLines {
                Before = before, After = after, Line = line, LineRule = W.LineSpacingRuleValues.Auto
            });
            properties.Append(new W.ParagraphMarkRunProperties(
                new W.RunFonts { Ascii = "Arial", HighAnsi = "Arial" }, new W.FontSize { Val = "24" }));
            p.ParagraphProperties = properties;
            if (text.Length != 0) p.Append(new W.Run(
                new W.RunProperties(new W.RunFonts { Ascii = "Arial", HighAnsi = "Arial" }, new W.FontSize { Val = "24" }),
                new W.Text(text) { Space = DocumentFormat.OpenXml.SpaceProcessingModeValues.Preserve }));
        });
    }

    private static double ReadBodySpacingBaselineGap(WordDocument source) {
        byte[] bytes = source.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic(), FontFamily = "Arial" }
        }).ToBytes();
        using var pdf = PdfPigDocument.Open(bytes);
        var words = Assert.Single(pdf.GetPages()).GetWords().ToDictionary(word => word.Text);
        return words["Alpha"].Letters[0].StartBaseLine.Y - words["Beta"].Letters[0].StartBaseLine.Y;
    }
}
