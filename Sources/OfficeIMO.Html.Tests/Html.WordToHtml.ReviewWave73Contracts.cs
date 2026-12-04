using OfficeIMO.Word.OpenXml;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class HtmlWordToHtml {
        [Fact]
        public void Test_WordToHtml_ComboBox_RoundTripsSelectedInternalValueWithDuplicateLabels() {
            using WordDocument document = WordDocument.Create();
            WordComboBox comboBox = document.AddParagraph().AddComboBox(new[] { "placeholder" });
            var properties = comboBox.Node.WChild("sdtPr").WChild("comboBox");
            properties.RemoveChildren(WordXml.W, "listItem");
            foreach ((string value, string label) in new[] { ("id-a", "Same label"), ("id-b", "Same label") }) {
                var item = properties.Append(properties.CreateElement(WordXml.W, "listItem"));
                item.SetAttribute(WordXml.W, "value", value);
                item.SetAttribute(WordXml.W, "displayText", label);
            }
            properties.SetAttribute(WordXml.W, "lastValue", "id-b");

            string html = document.ToHtml();

            Assert.Contains("value=\"Same label\" data-word-value=\"id-b\"", html,
                StringComparison.OrdinalIgnoreCase);
            using WordDocument roundTrip = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord();
            WordComboBox imported = Assert.Single(roundTrip.ComboBoxes);
            var importedItems = imported.Node.WChild("sdtPr").WChild("comboBox")
                .WElements("listItem")
                .ToArray();
            Assert.Equal(new[] { "id-a", "id-b" }, importedItems.Select(item => item.WAttr("value")).ToArray());
            Assert.All(importedItems, item => Assert.Equal("Same label", item.WAttr("displayText")));
            Assert.Equal("id-b", imported.SelectedValue);
        }

        [Fact]
        public void Test_WordToHtml_DropDownSelectsOneDisplayMatchBeforeAnInternalValueMatch() {
            using WordDocument document = WordDocument.Create();
            WordDropDownList dropDown = document.AddParagraph().AddDropDownList(new[] { "placeholder" });
            var properties = dropDown.Node.WChild("sdtPr").WChild("dropDownList");
            properties.RemoveChildren(WordXml.W, "listItem");
            foreach ((string value, string label) in new[] { ("Red", "R"), ("X", "Red") }) {
                var item = properties.Append(properties.CreateElement(WordXml.W, "listItem"));
                item.SetAttribute(WordXml.W, "value", value);
                item.SetAttribute(WordXml.W, "displayText", label);
            }
            dropDown.SelectedValue = "Red";

            string html = document.ToHtml();

            Assert.DoesNotContain("value=\"Red\" selected", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("value=\"X\" selected", html, StringComparison.OrdinalIgnoreCase);
            Assert.Equal(1, html.Split(new[] { " selected" }, StringSplitOptions.None).Length - 1);
            using WordDocument roundTrip = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord();
            WordDropDownList imported = Assert.Single(roundTrip.DropDownLists);
            var importedItems = imported.Node.WChild("sdtPr").WChild("dropDownList")
                .WElements("listItem")
                .ToArray();
            Assert.Equal(new[] { "Red", "X" }, importedItems.Select(item => item.WAttr("value")).ToArray());
            Assert.Equal("X", imported.SelectedValue);
        }

        [Fact]
        public void Test_WordToHtml_DropDownRoundTripsSelectedInternalValueWithDuplicateLabels() {
            const string html = "<select><option value='id-a'>Same label</option>"
                + "<option value='id-b' selected>Same label</option></select>";
            using WordDocument document =
                OfficeIMO.Html.HtmlConversionDocument.Parse(html)
                    .ToWord();
            WordDropDownList dropDown = Assert.Single(document.DropDownLists);

            string exported = document.ToHtml();

            Assert.Equal("id-b", dropDown.SelectedValue);
            Assert.Contains("value=\"id-b\" selected", exported,
                StringComparison.OrdinalIgnoreCase);
            Assert.Equal(1, exported.Split(new[] { " selected" },
                StringSplitOptions.None).Length - 1);
            using WordDocument roundTrip =
                OfficeIMO.Html.HtmlConversionDocument.Parse(exported)
                    .ToWord();
            Assert.Equal("id-b", Assert.Single(roundTrip.DropDownLists)
                .SelectedValue);
        }

        [Fact]
        public void Test_WordToHtml_DropDownPreservesSelectedEmptyInternalValueWithDuplicateLabels() {
            const string html = "<select><option value='' selected>Same label</option>"
                + "<option value='id-b'>Same label</option></select>";
            using WordDocument document =
                OfficeIMO.Html.HtmlConversionDocument.Parse(html)
                    .ToWord();
            WordDropDownList dropDown = Assert.Single(document.DropDownLists);

            string exported = document.ToHtml();

            Assert.Equal(string.Empty, dropDown.SelectedValue);
            Assert.Contains("value=\"\" selected", exported,
                StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("value=\"id-b\" selected", exported,
                StringComparison.OrdinalIgnoreCase);
            Assert.Equal(1, exported.Split(new[] { " selected" },
                StringSplitOptions.None).Length - 1);
        }
    }
}
