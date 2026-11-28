using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using System.Globalization;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using System.Reflection;
using System.Xml.Linq;
using MathParagraph = DocumentFormat.OpenXml.Math.Paragraph;
using OfficeMath = DocumentFormat.OpenXml.Math.OfficeMath;
using V = DocumentFormat.OpenXml.Vml;
using W14 = DocumentFormat.OpenXml.Office2010.Word;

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
        /// Removes the checkbox from the paragraph.
        /// </summary>
        public void RemoveCheckBox() {
            this.CheckBox?.Remove();
        }

        /// <summary>
        /// Sets the checked state of the paragraph's checkbox.
        /// </summary>
        /// <param name="value">New checked state.</param>
        public void SetCheckBoxValue(bool value) {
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
        public WordComboBox AddComboBox(System.Collections.Generic.IEnumerable<string> items, string? alias = null, string? tag = null, string? defaultValue = null) {
            var itemList = items?.ToList() ?? new List<string>();
            if (defaultValue != null && !itemList.Contains(defaultValue))
                throw new ArgumentException("The default combo box value must match one of the provided items.", nameof(defaultValue));

            OfficeXmlNode control = NewInlineControl(alias, tag);
            OfficeXmlNode list = WordStructuredDocumentTag.Child(control.WChild("sdtPr"), "comboBox", create: true);
            AddControlItems(list, itemList);
            string? selected = string.IsNullOrEmpty(defaultValue) ? itemList.FirstOrDefault() : defaultValue;
            AddEmptyControlRun(control);
            if (!string.IsNullOrEmpty(selected)) {
                list.SetAttribute(W, "lastValue", selected);
                WordStructuredDocumentTag.WriteText(_document, control, selected);
            }

            return new WordComboBox(_document, AttachInlineControl(control));
        }

        /// <summary>
        /// Adds a picture content control containing an image to the paragraph.
        /// </summary>
        /// <param name="filePath">Image file path.</param>
        /// <param name="width">Optional physical width of the image.</param>
        /// <param name="height">Optional physical height of the image.</param>
        /// <param name="alias">Optional alias for the control.</param>
        /// <param name="tag">Optional tag for the control.</param>
        /// <returns>The created <see cref="WordPictureControl"/> instance.</returns>
        public WordPictureControl AddPictureControl(string filePath, OfficeLength? width = null, OfficeLength? height = null, string? alias = null, string? tag = null) {
            var sdtRun = new SdtRun();

            var props = new SdtProperties();
            if (!string.IsNullOrEmpty(alias)) {
                props.Append(new SdtAlias() { Val = alias });
            }
            if (!string.IsNullOrEmpty(tag)) {
                props.Append(new Tag() { Val = tag });
            }
            var sdtIdValue = _document.GenerateSdtId();
            props.Append(new SdtId() { Val = new DocumentFormat.OpenXml.Int32Value(sdtIdValue) });
            props.Append(new SdtContentPicture());

            var content = new SdtContentRun();
            var imageRun = new Run();
            var imageParagraph = new WordParagraph(this._document, this._paragraph, imageRun);
            imageParagraph.AddImage(filePath, width, height);
            content.Append(imageRun);

            sdtRun.Append(props);
            sdtRun.Append(content);

            this._paragraph.Append(sdtRun);

            return new WordPictureControl(this._document, this._paragraph, sdtRun);
        }

        /// <summary>
        /// Adds a repeating section content control to the paragraph.
        /// </summary>
        /// <param name="sectionTitle">Optional title of the repeating section.</param>
        /// <param name="alias">Optional alias for the control.</param>
        /// <param name="tag">Optional tag for the control.</param>
        /// <returns>The created <see cref="WordRepeatingSection"/> instance.</returns>
        public WordRepeatingSection AddRepeatingSection(string? sectionTitle = null, string? alias = null, string? tag = null) {
            OfficeXmlNode control = NewInlineControl(alias, tag, addId: false);
            OfficeXmlNode properties = control.WChild("sdtPr");
            OfficeXmlNode section = InsertBeforeTerminalExtension(properties, properties.CreateElement(WordXml.W15, "repeatingSection", "w15"));
            if (!string.IsNullOrEmpty(sectionTitle))
                WordXmlNodes.SetAttribute(section, "w15", WordXml.W15, "sectionTitle", sectionTitle!);
            AddInlineControlId(properties);
            OfficeXmlNode content = WordStructuredDocumentTag.Child(control, "sdtContent", create: true);
            content.Append(WordRepeatingSection.CreateItem(content));
            return new WordRepeatingSection(_document, AttachInlineControl(control));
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
