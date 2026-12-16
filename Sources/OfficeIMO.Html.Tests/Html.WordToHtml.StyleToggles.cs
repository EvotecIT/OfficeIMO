using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Html;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;

namespace OfficeIMO.Tests;

public partial class HtmlWordToHtml {
    // Form field styles often reset every run property with w:val="0". A style class follows the value,
    // so such a style is not drawn bold or italic, and it turns off bold its base style turns on.
    [Fact]
    public void WordToHtml_StyleClass_FollowsTheBoldAndItalicValue() {
        using var input = new MemoryStream();
        using (WordprocessingDocument package = WordprocessingDocument.Create(input, WordprocessingDocumentType.Document, true)) {
            MainDocumentPart main = package.AddMainDocumentPart();
            main.Document = new Document(new Body(
                new Paragraph(
                    StyledRun("Off", "FieldValue"),
                    StyledRun("Bold", "FieldLabel"),
                    StyledRun("Unbolded", "Unbolded")),
                new Paragraph(new ParagraphProperties(new ParagraphStyleId { Val = "Emphasis" }), StyledRun("Preserved", "OffInParagraph")),
                new Paragraph(new ParagraphProperties(new ParagraphStyleId { Val = "PlainParagraph" }), new Run(new Text("Plain")))));
            main.AddNewPart<StyleDefinitionsPart>().Styles = new Styles(
                new Style(new StyleName { Val = "Field value" }, new StyleRunProperties(new Bold { Val = false }, new Italic { Val = false })) {
                    Type = StyleValues.Character, StyleId = "FieldValue"
                },
                new Style(new StyleName { Val = "Field label" }, new StyleRunProperties(new Bold(), new Italic())) {
                    Type = StyleValues.Character, StyleId = "FieldLabel"
                },
                new Style(new StyleName { Val = "Unbolded" }, new BasedOn { Val = "FieldLabel" }, new StyleRunProperties(new Bold { Val = false })) {
                    Type = StyleValues.Character, StyleId = "Unbolded"
                },
                new Style(new StyleRunProperties(new Bold(), new Italic())) { Type = StyleValues.Paragraph, StyleId = "Emphasis" },
                new Style(new StyleRunProperties(new Bold { Val = false }, new Italic { Val = false })) {
                    Type = StyleValues.Character, StyleId = "OffInParagraph"
                },
                new Style(new StyleName { Val = "Plain paragraph" }, new StyleRunProperties(new Bold { Val = false }, new Italic { Val = false })) {
                    Type = StyleValues.Paragraph, StyleId = "PlainParagraph"
                });
        }
        input.Position = 0;
        using WordDocument document = WordDocument.Load(input);

        string output = document.ToHtml(new WordHtmlExportOptions {
            DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None }, IncludeParagraphClasses = true, IncludeRunClasses = true
        });

        HtmlConversionDocument html = HtmlConversionDocument.Parse(output);
        var computed = HtmlComputedStyleEngine.Compute(html);
        var off = Assert.Single(html.Document.QuerySelectorAll("span.FieldValue"));
        var bold = Assert.Single(html.Document.QuerySelectorAll("span.FieldLabel"));
        var unbolded = Assert.Single(html.Document.QuerySelectorAll("span.Unbolded"));
        var plain = Assert.Single(html.Document.QuerySelectorAll("p.PlainParagraph"));
        var preserved = Assert.Single(html.Document.QuerySelectorAll("span.OffInParagraph"));
        Assert.True(IsBold(computed[preserved].GetValue("font-weight")));
        Assert.Equal("italic", computed[preserved].GetValue("font-style"));
        Assert.False(IsBold(computed[off].GetValue("font-weight")));
        Assert.Equal("normal", computed[off].GetValue("font-style"));
        Assert.True(IsBold(computed[bold].GetValue("font-weight")));
        Assert.Equal("italic", computed[bold].GetValue("font-style"));
        Assert.False(IsBold(computed[unbolded].GetValue("font-weight")));
        Assert.Equal("italic", computed[unbolded].GetValue("font-style"));
        Assert.False(IsBold(computed[plain].GetValue("font-weight")));
        Assert.Equal("normal", computed[plain].GetValue("font-style"));
    }

    private static bool IsBold(string? weight) => weight is "bold" or "bolder" or "700" or "800" or "900";

    private static Run StyledRun(string text, string styleId) =>
        new(new RunProperties(new RunStyle { Val = styleId }), new Text(text) { Space = SpaceProcessingModeValues.Preserve });
}
