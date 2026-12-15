using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using DocumentFormat.OpenXml;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Drawing;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData("chart", false)]
    [InlineData("chart", true)]
    [InlineData("vml", false)]
    [InlineData("vml", true)]
    public void SaveAsPdf_MixedPictureRunPreservesFollowingDrawable(string kind, bool leadingText) {
        string sourcePath = Path.Combine(_directoryWithFiles, $"PdfMixedRunDrawable-{kind}-{leadingText}.docx");
        using WordDocument document = WordDocument.Create(sourcePath);
        WordParagraph paragraph = document.AddParagraph(leadingText ? "BeforeDrawable" : string.Empty);
        using var image = new MemoryStream(OfficeIMO.Tests.Pdf.PdfPngTestImages.CreateRgbPng(2, 1));
        paragraph.AddImage(image, OfficeIMO.OfficeLength.Pixels(16), OfficeIMO.OfficeLength.Pixels(32), new OfficeIMO.Word.WordImageOptions { FileName = "inline.png" });
        OfficeXmlNode drawableRun;
        if (kind == "chart") {
            WordChart chart = document.AddChart(OfficeIMO.OfficeChartType.Pie,
                new OfficeIMO.OfficeChartData(new[] { "One", "Two" }, new[] { new OfficeIMO.OfficeSeries("Values", new[] { 3D, 4D }) }),
                new WordChartOptions { Title = "MixedRunChart", Width = OfficeIMO.OfficeLength.Pixels(240), Height = OfficeIMO.OfficeLength.Pixels(160) });
            drawableRun = document.Paragraphs.Last().ParagraphNode.Child(WordXml.W, "r");
            Assert.True(drawableRun.Child(WordXml.W, "drawing").Exists);
        } else {
            WordShape shape = document.AddShape(OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(36), OfficeIMO.OfficeLength.Points(18), new WordShapeOptions { FillColor = OfficeIMO.OfficeColor.Parse("#CCB399"), StrokeColor = OfficeIMO.OfficeColor.Parse("#1A334D"), StrokeWidth = OfficeIMO.OfficeLength.Points(2.5), Vml = true });
            drawableRun = shape.ShapeRunNode;
        }
        // The drawable's paragraph is the last body paragraph; its run content moves into the picture's run.
        Assert.Equal(document.Paragraphs.Last().ParagraphNode, drawableRun.Parent);
        OpenXmlElement[] moved = WordNodeXml.Read<W.Run>(drawableRun).ChildElements
            .Where(child => child is not W.RunProperties).Select(child => child.CloneNode(true)).ToArray();
        WordPartXml.EditBody(document, body => body.Elements<W.Paragraph>().Last().Remove());
        paragraph.EditRun(sourceRun => {
            sourceRun.Append(moved);
            sourceRun.Append(new W.Text("AfterDrawable"));
        });
        document.Save();
        string sourceXml = WordPartXml.Document(document).OuterXml;
        byte[] bytes = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        Assert.Equal(sourceXml, WordPartXml.Document(document).OuterXml);
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        Assert.Single(pdf.GetPages().SelectMany(page => page.GetImages()));
        var words = pdf.GetPages().SelectMany(page => page.GetWords()).ToArray();
        string text = string.Concat(pdf.GetPages().Select(page => page.Text));
        Assert.Contains("AfterDrawable", text);
        if (leadingText) Assert.Contains("BeforeDrawable", text);
        if (kind == "chart") Assert.Single(words, word => word.Text == "MixedRunChart");
        else Assert.Single(System.Text.RegularExpressions.Regex.Matches(PdfOperatorSearchText.From(bytes), "0\\.8 0\\.702 0\\.6 rg").Cast<System.Text.RegularExpressions.Match>());
    }
}
