using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using System.Globalization;

namespace OfficeIMO.Word {
    // Contains public methods for editing paragraphs.
    public partial class WordParagraph {
        /// <summary>
        /// Adds a simple content control (structured document tag) to the paragraph.
        /// </summary>
        /// <param name="text">Initial text of the control.</param>
        /// <param name="alias">Optional alias for the content control.</param>
        /// <param name="tag">Optional tag for the content control.</param>
        /// <returns>The created <see cref="WordStructuredDocumentTag"/> instance.</returns>
        public WordStructuredDocumentTag AddStructuredDocumentTag(string text = "", string? alias = null, string? tag = null) {
            OfficeXmlNode control = NewInlineControl(alias, tag);
            WordStructuredDocumentTag.WriteText(_document, control, text);
            return new WordStructuredDocumentTag(_document, AttachInlineControl(control));
        }

        /// <summary>
        /// Adds a checkbox content control to the paragraph.
        /// </summary>
        /// <param name="isChecked">Initial checked state.</param>
        /// <param name="alias">Optional alias for the control.</param>
        /// <param name="tag">Optional tag for the control.</param>
        /// <returns>The created <see cref="WordCheckBox"/> instance.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordCheckBox AddCheckBox(bool isChecked = false, string? alias = null, string? tag = null) {
            OfficeXmlNode control = NewInlineControl(alias, tag);
            OfficeXmlNode properties = control.WChild("sdtPr");
            OfficeXmlNode box = properties.Append(properties.CreateElement(WordXml.W14, "checkbox", "w14"));
            OfficeXmlNode check = box.Append(box.CreateElement(WordXml.W14, "checked", "w14"));
            WordXmlNodes.SetAttribute(check, "w14", WordXml.W14, "val", isChecked ? "1" : "0");
            AddCheckBoxState(box, "checkedState", WordCheckBox.CheckedStateValue);
            AddCheckBoxState(box, "uncheckedState", WordCheckBox.UncheckedStateValue);

            var result = new WordCheckBox(_document, AttachInlineControl(control));
            result.IsChecked = isChecked;
            return result;
        }

        /// <summary>
        /// Sets the checked state of the paragraph's checkbox.
        /// </summary>
        /// <param name="value">New checked state.</param>
        [PowerForge.Fluent.FluentMutator]
        internal void SetCheckBoxValue(bool value) {
            if (this.CheckBox != null) {
                this.CheckBox.IsChecked = value;
            }
        }
        /// <summary>
        /// Adds a date picker content control to the paragraph.
        /// </summary>
        /// <param name="date">Initial date value.</param>
        /// <param name="alias">Optional alias for the control.</param>
        /// <param name="tag">Optional tag for the control.</param>
        /// <returns>The created <see cref="WordDatePicker"/> instance.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordDatePicker AddDatePicker(System.DateTime? date = null, string? alias = null, string? tag = null) {
            OfficeXmlNode control = NewInlineControl(alias, tag);
            OfficeXmlNode property = WordStructuredDocumentTag.Child(control.WChild("sdtPr"), "date", create: true);
            if (date.HasValue) property.SetAttribute(W, "fullDate",
                System.Xml.XmlConvert.ToString(date.Value, System.Xml.XmlDateTimeSerializationMode.RoundtripKind));
            AddEmptyControlRun(control);
            return new WordDatePicker(_document, AttachInlineControl(control));
        }

        /// <summary>
        /// Adds a dropdown list content control to the paragraph.
        /// </summary>
        /// <param name="items">Items to include in the list.</param>
        /// <param name="alias">Optional alias for the control.</param>
        /// <param name="tag">Optional tag for the control.</param>
        /// <returns>The created <see cref="WordDropDownList"/> instance.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordDropDownList AddDropDownList(System.Collections.Generic.IEnumerable<string> items, string? alias = null, string? tag = null) {
            OfficeXmlNode control = NewInlineControl(alias, tag);
            OfficeXmlNode list = WordStructuredDocumentTag.Child(control.WChild("sdtPr"), "dropDownList", create: true);
            AddControlItems(list, items ?? Enumerable.Empty<string>());
            AddEmptyControlRun(control);
            return new WordDropDownList(_document, AttachInlineControl(control));
        }

        /// <summary>
        /// Adds a combo box content control to the paragraph.
        /// </summary>
        /// <param name="items">Items to include in the combo box.</param>
        /// <param name="alias">Optional alias for the control.</param>
        /// <param name="tag">Optional tag for the control.</param>
        /// <param name="defaultValue">Optional default value to display; must match one of the provided items.</param>
        /// <returns>The created <see cref="WordComboBox"/> instance.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordComboBox AddComboBox(System.Collections.Generic.IEnumerable<string> items, string? alias = null, string? tag = null, string? defaultValue = null) {
            var itemList = items?.ToList() ?? new List<string>();
            if (defaultValue != null && !itemList.Contains(defaultValue))
                throw new ArgumentException("The default combo box value must match one of the provided items.", nameof(defaultValue));

            OfficeXmlNode control = NewInlineControl(alias, tag);
            OfficeXmlNode list = WordStructuredDocumentTag.Child(control.WChild("sdtPr"), "comboBox", create: true);
            AddControlItems(list, itemList);
            string? selected = string.IsNullOrEmpty(defaultValue) ? itemList.FirstOrDefault() : defaultValue;
            AddEmptyControlRun(control);
            if (selected is { Length: > 0 }) {
                list.SetAttribute(W, "lastValue", selected);
                WordStructuredDocumentTag.WriteText(_document, control, selected);
            }

            return new WordComboBox(_document, AttachInlineControl(control));
        }

        /// <summary>
        /// Adds a picture content control containing an image to the paragraph.
        /// </summary>
        /// <param name="path">Image file path.</param>
        /// <param name="width">Optional physical width of the image.</param>
        /// <param name="height">Optional physical height of the image.</param>
        /// <param name="alias">Optional alias for the control.</param>
        /// <param name="tag">Optional tag for the control.</param>
        /// <returns>The created <see cref="WordPictureControl"/> instance.</returns>
        public WordPictureControl AddPictureControl(string path, OfficeLength? width = null, OfficeLength? height = null, string? alias = null, string? tag = null) {
            OfficeXmlNode paragraph = ParagraphNode;
            OfficeXmlNode control = NewInlineControl(alias, tag, addId: true);
            WordStructuredDocumentTag.Child(control.WChild("sdtPr"), "picture", create: true);
            OfficeXmlNode content = WordStructuredDocumentTag.Child(control, "sdtContent", create: true);
            OfficeXmlNode run = WordStructuredDocumentTag.Child(content, "r", create: true);
            WordParagraph.Wrap(_document, paragraph, run).AddImage(path, width, height);
            control = AttachInlineControl(control);
            return new WordPictureControl(this, control);
        }

        /// <summary>
        /// Adds a repeating section content control. Word only accepts one around whole paragraphs, so it takes the place of
        /// this paragraph when the paragraph is empty, and follows it otherwise. Its items start with the paragraph's format.
        /// </summary>
        /// <param name="sectionTitle">Optional title of the repeating section.</param>
        /// <param name="alias">Optional alias for the control.</param>
        /// <param name="tag">Optional tag for the control.</param>
        /// <returns>The created <see cref="WordRepeatingSection"/> instance.</returns>
        public WordRepeatingSection AddRepeatingSection(string? sectionTitle = null, string? alias = null, string? tag = null) {
            OfficeXmlNode control = NewInlineControl(alias, tag);
            OfficeXmlNode properties = control.WChild("sdtPr");
            OfficeXmlNode section = InsertBeforeTerminalExtension(properties, properties.CreateElement(WordXml.W15, "repeatingSection", "w15"));
            if (!string.IsNullOrEmpty(sectionTitle))
                section.Append(section.CreateElement(WordXml.W15, "sectionTitle", "w15")).SetAttribute(W, "val", sectionTitle);
            OfficeXmlNode content = WordStructuredDocumentTag.Child(control, "sdtContent", create: true);

            OfficeXmlNode paragraph = ParagraphNode;
            OfficeXmlNode story = paragraph.Parent;
            if (story.IsNone) throw new InvalidOperationException("Add the paragraph to the document before adding a repeating section.");
            bool endsSection = WordSection.IsSectionBoundaryParagraph(paragraph);
            OfficeXmlNode added = story.InsertBefore(control, endsSection ? paragraph : paragraph.NextSibling);
            content = added.WChild("sdtContent");
            // A new table cell starts with a run that holds nothing yet.
            bool isEmpty = paragraph.Elements().All(child => child.IsW("pPr") || (child.IsW("r") &&
                child.Elements().All(part => part.IsW("rPr") || (part.IsW("t") && part.InnerText.Length == 0))));
            if (!endsSection && isEmpty) {
                OfficeXmlNode item = content.Append(WordRepeatingSection.CreateItem(_document, content, default));
                paragraph.Remove();
                item.WChild("sdtContent").Append(paragraph);
            } else {
                content.Append(WordRepeatingSection.CreateItem(_document, content, paragraph));
            }
            WordStructuredDocumentTag.MarkChanged(_document, added);
            return new WordRepeatingSection(_document, added);
        }
        private OfficeXmlNode NewInlineControl(string? alias, string? tag, bool addId = true) {
            OfficeXmlNode control = ParagraphNode.CreateElement(W, "sdt");
            OfficeXmlNode properties = WordStructuredDocumentTag.Child(control, "sdtPr", create: true);
            if (!string.IsNullOrEmpty(alias)) WordStructuredDocumentTag.Child(properties, "alias", create: true).SetAttribute(W, "val", alias);
            if (!string.IsNullOrEmpty(tag)) WordStructuredDocumentTag.Child(properties, "tag", create: true).SetAttribute(W, "val", tag);
            if (addId) AddInlineControlId(properties);
            return control;
        }

        private void AddInlineControlId(OfficeXmlNode properties) =>
            WordStructuredDocumentTag.Child(properties, "id", create: true)
                .SetAttribute(W, "val", _document.GenerateSdtId().ToString(CultureInfo.InvariantCulture));

        private OfficeXmlNode AttachInlineControl(OfficeXmlNode control) {
            OfficeXmlNode added = InsertBeforeTerminalExtension(ParagraphNode, control);
            WordStructuredDocumentTag.MarkChanged(_document, added);
            return added;
        }

        private static void AddEmptyControlRun(OfficeXmlNode control) {
            OfficeXmlNode content = WordStructuredDocumentTag.Child(control, "sdtContent", create: true);
            WordStructuredDocumentTag.Child(content, "r", create: true);
        }

        private static void AddControlItems(OfficeXmlNode list, IEnumerable<string> labels) {
            foreach (string label in labels) {
                OfficeXmlNode item = InsertBeforeTerminalExtension(list, list.CreateElement(W, "listItem"));
                item.SetAttribute(W, "displayText", label);
                item.SetAttribute(W, "value", label);
            }
        }

        private static void AddCheckBoxState(OfficeXmlNode box, string name, string symbol) {
            OfficeXmlNode state = InsertBeforeTerminalExtension(box, box.CreateElement(WordXml.W14, name, "w14"));
            WordXmlNodes.SetAttribute(state, "w14", WordXml.W14, "font", WordCheckBox.SymbolFont);
            WordXmlNodes.SetAttribute(state, "w14", WordXml.W14, "val", symbol);
        }
    }
}
