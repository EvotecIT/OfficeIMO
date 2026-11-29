using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class HtmlWordToHtml {
        [Fact]
        public void Test_WordToHtml_ComboBox_ExportsCanonicalSelectedInternalValue() {
            using WordDocument document = WordDocument.Create();
            WordComboBox comboBox = document.AddParagraph().AddComboBox(new[] { "placeholder" });
            OfficeXmlNode properties = comboBox.Node.WChild("sdtPr").WChild("comboBox");
            OfficeXmlNode item = Assert.Single(properties.WElements("listItem"));
            item.SetAttribute(WordXml.W, "value", "ID-A");
            item.SetAttribute(WordXml.W, "displayText", "Visible label");
            comboBox.SelectedValue = "id-a";

            string html = document.ToHtml();

            Assert.Contains("value=\"Visible label\" data-word-value=\"ID-A\"", html,
                StringComparison.OrdinalIgnoreCase);
            using WordDocument roundTrip = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord();
            WordComboBox imported = Assert.Single(roundTrip.ComboBoxes);
            Assert.Equal("ID-A", imported.SelectedValue);
            Assert.Equal(new[] { "Visible label" }, imported.Items.ToArray());
        }
    }

    public partial class Html {
        [Fact]
        public void HtmlToWord_ComboBox_MatchesInternalValueCaseInsensitively() {
            const string html = "<p><input type=\"text\" list=\"word-combo-1\" value=\"Visible label\" data-word-value=\"id-a\"><datalist id=\"word-combo-1\"><option value=\"Visible label\" data-word-value=\"ID-A\"></option></datalist></p>";

            using WordDocument document = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord();

            WordComboBox comboBox = Assert.Single(document.ComboBoxes);
            Assert.Equal("ID-A", comboBox.SelectedValue);
            OfficeXmlNode item = Assert.Single(comboBox.Node.WChild("sdtPr").WChild("comboBox")
                .WElements("listItem"));
            Assert.Equal("ID-A", item.WAttr("value"));
            Assert.Equal("Visible label", item.WAttr("displayText"));
        }
    }
}
