using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using UglyToad.PdfPig;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Xunit;
using OfficeIMO.Drawing;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData("hyperlink", "body")]
    [InlineData("hyperlink", "header")]
    [InlineData("sdt", "body")]
    [InlineData("sdt", "header")]
    [InlineData("nested", "body")]
    [InlineData("nested", "header")]
    public void MixedTextBoxWrappedEquationsRetainSelectedSiblings(string wrapper, string scope) {
        using WordDocument document = CreateJoinedParagraphDocument();
        WordParagraph paragraph = scope == "body" ? document.AddParagraph("PREFIX")
            : document.PageSetup.Header.AddParagraph("PREFIX");
        paragraph.AddText(string.Empty).AddTextBox("BOX", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
        paragraph.Edit(paragraphXml => {
            W.Run boxRun = paragraphXml.Elements<W.Run>().Last();
            boxRun.Remove();
            var children = new DocumentFormat.OpenXml.OpenXmlElement[] {
                new W.Run(new W.RunProperties(new W.FontSize { Val = "28" }), new W.Text("LINKSTART")),
                new DocumentFormat.OpenXml.Math.OfficeMath(new DocumentFormat.OpenXml.Math.Run(new DocumentFormat.OpenXml.Math.Text("MATH"))),
                boxRun, new W.Run(new W.Text("LINKEND"))
            };
            DocumentFormat.OpenXml.OpenXmlElement content = wrapper == "hyperlink"
                ? new W.Hyperlink(children) { Anchor = "equation_target" }
                : new W.SdtRun(new W.SdtProperties(new W.SdtId { Val = 2078 }), new W.SdtContentRun(children));
            if (wrapper == "nested") content = new W.Hyperlink(content) { Anchor = "equation_target" };
            paragraphXml.Append(content);
        });
        paragraph.AddText("ENDTEXT");
        if (scope != "body") {
            document.PageSetup.Header.AddParagraph().AddField(WordFieldType.SectionPages);
            document.AddParagraph("BODY");
        }
        document.AddParagraph("TARGET").AddBookmark("equation_target");
        string original = paragraph.Xml().OuterXml;
        Assert.Empty(document.ValidateDocument());
        using var pdf = PdfDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var letters = pdf.GetPages().SelectMany(page => page.Letters).ToArray();
        string visible = string.Concat(letters.Select(letter => letter.Value));
        int previous = -1;
        foreach (string token in new[] { "PREFIX", "LINKSTART", "MATH", "BOX", "LINKEND", "ENDTEXT" }) {
            Assert.Equal(1, visible.Split(new[] { token }, StringSplitOptions.None).Length - 1);
            int position = visible.IndexOf(token, StringComparison.Ordinal);
            Assert.True(position > previous, visible);
            previous = position;
        }
        int mathIndex = visible.IndexOf("MATH", StringComparison.Ordinal);
        Assert.All(letters.Skip(mathIndex).Take(4), letter => Assert.Equal(14D, letter.PointSize, precision: 3));
        Assert.Equal(original, paragraph.Xml().OuterXml);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void MixedTextBoxRetainsSiblingChartAndGroup(bool chart) {
        using WordDocument document = CreateJoinedParagraphDocument();
        WordParagraph paragraph;
        if (chart) {
            document.AddChart(OfficeIMO.OfficeChartType.Pie,
                new OfficeIMO.OfficeChartData(new[] { "FIRST", "SECOND" }, new[] { new OfficeIMO.OfficeSeries("Values", new[] { 4D, 2D }) }),
                new WordChartOptions { Title = "MIXEDCHART", Width = OfficeIMO.OfficeLength.Pixels(240), Height = OfficeIMO.OfficeLength.Pixels(150) });
            paragraph = document.Paragraphs.Last();
        } else {
            paragraph = document.AddParagraph("PREFIX");
            paragraph.AddShape(OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(36D), OfficeIMO.OfficeLength.Points(20D), new WordShapeOptions { FillColor = OfficeIMO.OfficeColor.Parse("#CCB399"), Vml = true });
            paragraph.Edit(paragraphXml => {
                var rectangle = paragraphXml.Descendants<DocumentFormat.OpenXml.Vml.Rectangle>().Single();
                var picture = Assert.IsType<W.Picture>(rectangle.Parent);
                rectangle.Remove();
                var group = new DocumentFormat.OpenXml.Vml.Group(rectangle) {
                    Style = "position:absolute;left:120pt;top:100pt;width:36pt;height:20pt;z-index:-1;mso-position-horizontal-relative:page;mso-position-vertical-relative:page",
                    CoordinateSize = "36,20"
                };
                picture.Append(group);
            });
        }
        paragraph.AddTextBox("BOX", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
        paragraph.AddText("SUFFIX");
        Assert.Empty(document.ValidateDocument());
        var result = document.ConvertToPdfWithEvidence(new WordPdfExportOptions { IncludePageNumbers = false });
        byte[] bytes = result.Value.ToBytes();
        if (chart) {
            using var pdf = PdfDocument.Open(bytes);
            Assert.Contains("MIXEDCHART", string.Concat(pdf.GetPages().SelectMany(page => page.Letters).Select(letter => letter.Value)));
        } else {
            string content = PdfOperatorSearchText.From(bytes);
            Assert.True(content.Contains("0.8 0.702 0.6 rg"),
                string.Join("; ", result.Report.Warnings.Select(warning => warning.Code + ":" + warning.Message)) +
                "; paints=" + string.Join(";", System.Text.RegularExpressions.Regex.Matches(content, @"[\d.]+ [\d.]+ [\d.]+ rg").Cast<System.Text.RegularExpressions.Match>().Select(match => match.Value)));
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void MixedTextBoxParagraphSpacingIsAppliedOnce(bool before) {
        double Measure(double spacing) {
            using WordDocument document = CreateJoinedParagraphDocument();
            WordParagraph paragraph = document.AddParagraph("PREFIX");
            paragraph.SpacingBefore = global::OfficeIMO.OfficeLength.Points(before ? spacing : 0D);
            paragraph.SpacingAfter = global::OfficeIMO.OfficeLength.Points(before ? 0D : spacing);
            paragraph.AddTextBox("BOX", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
            paragraph.AddText("SUFFIX");
            document.AddParagraph("AFTER").SpacingBefore = global::OfficeIMO.OfficeLength.Zero;
            var pdf = OfficeIMO.Pdf.PdfReadDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
            return Assert.Single(pdf.Pages.SelectMany(page => page.GetTextSpans()),
                span => span.Text.Contains(before ? "PREFIX" : "AFTER")).Y;
        }
        Assert.Equal(24D, Math.Abs(Measure(24D) - Measure(0D)), precision: 3);
    }

    [Theory]
    [InlineData("body", false)]
    [InlineData("body", true)]
    [InlineData("header", false)]
    [InlineData("header", true)]
    public void MixedTextBoxEquationContentIsEmittedOnceInSourceOrder(string scope, bool equationOnlyPrefix) {
        using WordDocument document = CreateJoinedParagraphDocument();
        WordParagraph paragraph = scope == "body" ? document.AddParagraph(equationOnlyPrefix ? "" : "PREFIX")
            : document.PageSetup.Header.AddParagraph(equationOnlyPrefix ? "" : "PREFIX");
        paragraph.AddEquation("<m:oMath xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:r><m:t>MATH</m:t></m:r></m:oMath>");
        // A box added to the original text run precedes the following math
        // element. Use the new run after the equation to author this order.
        paragraph.AddText(string.Empty).AddTextBox("BOX", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
        paragraph.AddText("SUFFIX");
        if (scope != "body") {
            document.PageSetup.Header.AddParagraph().AddField(WordFieldType.SectionPages);
            document.AddParagraph("BODY");
        }
        Assert.Empty(document.ValidateDocument());
        using var export = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }, out OfficeIMO.OfficeConversionReport report);
        // The equation stays linear text beside the box, in a header too.
        Assert.Single(report.Diagnostics, item => item.Code == "native-equation-linear-text");
        using var pdf = PdfDocument.Open(export.ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        string visible = string.Concat(pdf.GetPages().SelectMany(page => page.Letters).Select(letter => letter.Value));
        foreach (string token in equationOnlyPrefix ? new[] { "MATH", "BOX", "SUFFIX" } : new[] { "PREFIX", "MATH", "BOX", "SUFFIX" })
            Assert.Equal(1, visible.Split(new[] { token }, StringSplitOptions.None).Length - 1);
        Assert.True(visible.IndexOf("MATH", StringComparison.Ordinal) < visible.IndexOf("BOX", StringComparison.Ordinal), visible);
        Assert.True(visible.IndexOf("BOX", StringComparison.Ordinal) < visible.IndexOf("SUFFIX", StringComparison.Ordinal), visible);
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void MixedTextBoxNoteReferencesAreOwnedOnce(bool endnote, bool sharedRun) {
        using WordDocument document = CreateJoinedParagraphDocument();
        document.Sections[0].AddEndnoteProperties(WordNumberFormat.Decimal);
        WordParagraph paragraph = document.AddParagraph("PREFIX");
        paragraph.AddTextBox("BOX", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
        paragraph.AddText("SUFFIX");
        if (endnote) paragraph.AddEndnote("NOTEBODY"); else paragraph.AddFootnote("NOTEBODY");
        paragraph.Edit(paragraphXml => {
            if (sharedRun) {
                var runs = paragraphXml.Elements<W.Run>().ToArray();
                foreach (W.Run run in runs.Skip(1)) {
                    foreach (var child in run.ChildElements.Where(child => child is not W.RunProperties).ToArray()) {
                        child.Remove(); runs[0].Append(child);
                    }
                    run.Remove();
                }
            } else {
                // A reference-only tail is valid imported Word content; it must
                // survive even when it has no adjacent text to trigger a flush.
                DocumentFormat.OpenXml.OpenXmlElement reference = endnote
                    ? paragraphXml.Descendants<W.EndnoteReference>().Single()
                    : paragraphXml.Descendants<W.FootnoteReference>().Single();
                reference.Remove();
                paragraphXml.Append(new W.Run(reference));
            }
        });
        string before = paragraph.Xml().OuterXml;
        Assert.Empty(document.ValidateDocument());
        using var pdf = PdfDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        string visible = string.Concat(pdf.GetPages().SelectMany(page => page.Letters).Select(letter => letter.Value));
        Assert.Equal(2, visible.Count(character => character == '1')); // Anchor and note-body label.
        Assert.Contains("NOTEBODY", visible);
        Assert.Equal(before, paragraph.Xml().OuterXml);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void MixedTextBoxRetainsSiblingShapePaint(bool drawingMl) {
        using WordDocument document = CreateJoinedParagraphDocument();
        WordParagraph paragraph = document.AddParagraph("PREFIX");
        paragraph.AddTextBox("BOX", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
        WordShape shape = drawingMl ? paragraph.AddShape(OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(36D), OfficeIMO.OfficeLength.Points(20D))
            : paragraph.AddShape(OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(36D), OfficeIMO.OfficeLength.Points(20D), new WordShapeOptions { FillColor = OfficeIMO.OfficeColor.Parse("#CCB399"), Vml = true });
        shape.FillColor = OfficeColor.Parse("#CCB399");
        paragraph.AddText("SUFFIX");
        Assert.Empty(document.ValidateDocument());
        byte[] bytes = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        Assert.Contains("0.8 0.702 0.6 rg", PdfOperatorSearchText.From(bytes));
    }

    [Theory]
    [InlineData(1, false)]
    [InlineData(0, false)]
    [InlineData(1, true)]
    public void MixedTextBoxPicturesRespectTheOriginalParagraphImageLimit(int limit, bool placed) {
        using WordDocument document = CreateJoinedParagraphDocument();
        WordParagraph paragraph = document.AddParagraph("PREFIX");
        // A floating box with floating pictures beside it takes the placed route, which keeps the same limit.
        paragraph.AddTextBox("BOX", new WordTextBoxOptions { Wrapping = placed ? WordTextWrapping.InFrontOfText : WordTextWrapping.Square });
        for (int index = 0; index < 2; index++) {
            using var image = new MemoryStream(OfficeIMO.Tests.Pdf.PdfPngTestImages.CreateRgbPng(2, 1));
            WordImage picture = paragraph.AddImage(image, OfficeIMO.OfficeLength.Pixels(16D), OfficeIMO.OfficeLength.Pixels(32D), new WordImageOptions { FileName = "picture" + index + ".png", Wrapping = placed ? WordTextWrapping.InFrontOfText : WordTextWrapping.InLineWithText });
            if (!placed) continue;
            picture.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
            picture.VerticalPositionRelativeFrom = WordVerticalRelativePosition.Page;
            picture.HorizontalPositionOffset = OfficeIMO.OfficeLength.Points(100D + 50D * index);
            picture.VerticalPositionOffset = OfficeIMO.OfficeLength.Points(500D);
        }
        var options = new WordPdfExportOptions { IncludePageNumbers = false, MaxImagesPerParagraph = limit };
        if (limit <= 0) Assert.Throws<ArgumentOutOfRangeException>(() => document.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        else Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => document.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
    }
}
