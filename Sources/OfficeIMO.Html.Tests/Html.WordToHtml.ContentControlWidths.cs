using AngleSharp.Dom;
using AngleSharp.Html.Parser;
using OfficeIMO.Html;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using OfficeIMO.Word.OpenXml;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class HtmlWordToHtml {
        private const string FitToValueStyle = "field-sizing:content;max-width:100%";

        // A browser draws a text box 20 characters wide whatever it holds, so this value was cut off
        // after "Question reference n".
        [Fact]
        public void Test_WordToHtml_TextContentControlInputFitsItsValue() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph().AddStructuredDocumentTag("Question reference number: ", "Question Reference Number", "question");

            IElement input = SingleFormControl(document.ToHtml(), "input");

            Assert.Equal("Question reference number: ", input.GetAttribute("value"));
            Assert.Equal("27", input.GetAttribute("size"));
            Assert.Equal(FitToValueStyle, input.GetAttribute("style"));
        }

        [Fact]
        public void Test_WordToHtml_TextContentControlInputCountsCharactersAsTheyAreSeen() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph().AddStructuredDocumentTag("Café \U0001F600", "Greeting", "greeting");

            IElement input = SingleFormControl(document.ToHtml(), "input");

            Assert.Equal("6", input.GetAttribute("size"));
        }

        [Fact]
        public void Test_WordToHtml_MultilineTextContentControlTextAreaFitsItsLines() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph().AddStructuredDocumentTag("Short\nA much longer second line\r\nEnd", "Review notes", "notes");

            IElement textArea = SingleFormControl(document.ToHtml(), "textarea");

            Assert.Equal("25", textArea.GetAttribute("cols"));
            Assert.Equal("3", textArea.GetAttribute("rows"));
            Assert.Equal(FitToValueStyle, textArea.GetAttribute("style"));
        }

        [Fact]
        public void Test_WordToHtml_ComboBoxInputFitsItsSelectedText() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph().AddComboBox(
                new[] { "1", "[Parl Team to insert before tabling]" },
                "No. of pages",
                "pages",
                defaultValue: "[Parl Team to insert before tabling]");

            IElement input = SingleFormControl(document.ToHtml(), "input");

            Assert.Equal("[Parl Team to insert before tabling]", input.GetAttribute("value"));
            Assert.Equal("36", input.GetAttribute("size"));
            Assert.Equal(FitToValueStyle, input.GetAttribute("style"));
        }

        [Fact]
        public void Test_WordToHtml_ComboBoxInputFitsTheDisplayTextOfADistinctValue() {
            using WordDocument document = WordDocument.Create();
            WordComboBox comboBox = document.AddParagraph().AddComboBox(new[] { "placeholder" });
            var properties = comboBox.Node.WChild("sdtPr").WChild("comboBox");
            var item = Assert.Single(properties.WElements("listItem"));
            item.SetAttribute(WordXml.W, "value", "id");
            item.SetAttribute(WordXml.W, "displayText", "A visible label");
            properties.SetAttribute(WordXml.W, "lastValue", "id");

            IElement input = SingleFormControl(document.ToHtml(), "input");

            Assert.Equal("A visible label", input.GetAttribute("value"));
            Assert.Equal("15", input.GetAttribute("size"));
        }

        // Word draws a content control as wide as its text, so the HTML carries nothing Word lacks.
        // Without a stylesheet, HTML to Word reads inline declarations as written rather than through
        // its CSS parser, which drops properties it doesn't know, so both paths are covered.
        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void Test_WordToHtml_FittedContentControlsRoundTripWithoutCssDiagnostics(bool includeDefaultCss) {
            using WordDocument document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraph();
            paragraph.AddStructuredDocumentTag("Question reference number: ", "Question Reference Number", "question");
            document.AddParagraph().AddStructuredDocumentTag("Line one\nLine two", "Review notes", "notes");
            document.AddParagraph().AddComboBox(new[] { "Email", "Phone" }, "Contact method", "contact-method", defaultValue: "Phone");

            string html = document.ToHtml(new WordHtmlExportOptions { DocumentOutput = { DefaultStyles = includeDefaultCss ? OfficeHtmlStyleDelivery.Inline : OfficeHtmlStyleDelivery.None } });
            HtmlToWordResult conversion = HtmlConversionDocument.Parse(html).ConvertToWordWithEvidence(new HtmlWordExportOptions());
            using WordDocument roundTrip = conversion.Value;

            Assert.Empty(conversion.Report.NativeDiagnostics
                .Where(diagnostic => diagnostic.Code.StartsWith("unsupported-css", StringComparison.Ordinal))
                .Select(diagnostic => diagnostic.Code + " " + diagnostic.Source));
            string?[] texts = roundTrip.StructuredDocumentTags.Select(control => control.Text).ToArray();
            Assert.Contains("Question reference number: ", texts);
            Assert.Contains("Line one\nLine two", texts);
            Assert.Equal("Phone", Assert.Single(roundTrip.ComboBoxes).SelectedValue);
        }

        [Theory]
        [InlineData("<input type=\"text\" value=\"Phone\" style=\"max-width:100%\">", null)]
        [InlineData("<textarea style=\"max-width:100%\">Line one\nLine two</textarea>", null)]
        [InlineData("<input type=\"text\" value=\"Phone\" style=\"max-width:none\">", null)]
        [InlineData("<input type=\"text\" value=\"Phone\" style=\"max-width:50px\">", "unsupported-css-value input:max-width")]
        [InlineData("<p style=\"max-width:100%\">Text</p>", "unsupported-css-declaration p:max-width")]
        [InlineData("<input type=\"text\" value=\"Phone\" style=\"field-sizing:content\">", null)]
        [InlineData("<textarea style=\"field-sizing:content\">Line one\nLine two</textarea>", null)]
        [InlineData("<input type=\"text\" value=\"Phone\" style=\"field-sizing:fixed\">", "unsupported-css-value input:field-sizing")]
        [InlineData("<p style=\"field-sizing:content\">Text</p>", "unsupported-css-declaration p:field-sizing")]
        public void HtmlToWord_FormControlFittedToItsTextIsWhatWordDoes(string body, string? expected) {
            HtmlToWordResult conversion = HtmlConversionDocument.Parse("<p>" + body + "</p>").ConvertToWordWithEvidence(new HtmlWordExportOptions());
            using WordDocument document = conversion.Value;

            string[] diagnostics = conversion.Report.NativeDiagnostics
                .Where(diagnostic => diagnostic.Code.StartsWith("unsupported-css", StringComparison.Ordinal))
                .Select(diagnostic => diagnostic.Code + " " + diagnostic.Source)
                .ToArray();
            Assert.Equal(expected == null ? Array.Empty<string>() : new[] { expected }, diagnostics);
        }

        private static IElement SingleFormControl(string html, string tagName) =>
            Assert.Single(new HtmlParser().ParseDocument(html).QuerySelectorAll("body " + tagName));
    }
}
