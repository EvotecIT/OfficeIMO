using AngleSharp.Dom;
using System.Globalization;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word.Html {
    internal partial class WordToHtmlConverter {
        IElement CreateCheckBoxInput(IDocument htmlDoc, WordCheckBox checkBox) {
            ReleaseReplacedContentControlContent(htmlDoc, checkBox.SdtRunNode());
            var input = CreateOutputElement(htmlDoc, "input");
            SetOutputAttribute(input, "type", "checkbox", "CheckBox:type");
            SetOutputAttribute(input, "disabled", string.Empty, "CheckBox:disabled");

            if (checkBox.IsChecked) {
                SetOutputAttribute(input, "checked", string.Empty, "CheckBox:checked");
            }

            ApplyContentControlMetadata(input, checkBox.Alias, checkBox.Tag);

            return input;
        }

        IElement CreateDropDownListSelect(IDocument htmlDoc, WordDropDownList dropDownList, string displayText) {
            ReleaseReplacedContentControlContent(htmlDoc, dropDownList.SdtRunNode());
            var select = CreateOutputElement(htmlDoc, "select");
            SetOutputAttribute(select, "disabled", string.Empty, "DropDown:disabled");
            ApplyContentControlMetadata(select, dropDownList.Alias, dropDownList.Tag);

            IReadOnlyList<(string Value, string DisplayText)> items = dropDownList.ExportItems;
            int selectedIndex = -1;
            if (dropDownList.TryGetSelectedInternalValue(out string selectedInternalValue)) {
                for (int index = 0; index < items.Count; index++) {
                    if (string.Equals(items[index].Value, selectedInternalValue, StringComparison.OrdinalIgnoreCase)) {
                        selectedIndex = index;
                        break;
                    }
                }
            } else {
                string selectedDisplayText = displayText;
                for (int index = 0; index < items.Count; index++) {
                    if (string.Equals(items[index].DisplayText, selectedDisplayText, StringComparison.OrdinalIgnoreCase)) {
                        selectedIndex = index;
                        break;
                    }
                }
            }

            for (int index = 0; index < items.Count; index++) {
                (string Value, string DisplayText) item = items[index];
                var option = CreateOutputElement(htmlDoc, "option");
                SetOutputAttribute(htmlDoc, option, "value", item.Value, "DropDownOption:value");
                SetOutputText(htmlDoc, option, item.DisplayText, "DropDownOption:display-text");

                if (index == selectedIndex) {
                    SetOutputAttribute(option, "selected", string.Empty, "DropDownOption:selected");
                }

                select.AppendChild(option);
            }

            return select;
        }

        IEnumerable<INode> CreateComboBoxNodes(IDocument htmlDoc, WordComboBox comboBox, int formListIndex, string displayText) {
            ReleaseReplacedContentControlContent(htmlDoc, comboBox.SdtRunNode());
            string listId = "word-combo-" + formListIndex.ToString(CultureInfo.InvariantCulture);
            IReadOnlyList<(string Value, string DisplayText)> items = comboBox.ExportItems;
            string? selectedValue = comboBox.SdtRunNode().WChild("sdtPr").WChild("comboBox").WAttr("lastValue");
            if (string.IsNullOrEmpty(selectedValue)) selectedValue = displayText;
            (string Value, string DisplayText) selectedItem = items
                .FirstOrDefault(item =>
                    string.Equals(item.Value, selectedValue, StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(item.DisplayText, selectedValue, StringComparison.OrdinalIgnoreCase));
            string? selectedDisplayText = selectedItem.DisplayText;
            string? selectedInternalValue = selectedItem.Value;

            var input = CreateOutputElement(htmlDoc, "input");
            SetOutputAttribute(input, "type", "text", "ComboBox:type");
            SetOutputAttribute(input, "disabled", string.Empty, "ComboBox:disabled");
            SetOutputAttribute(input, "list", listId, "ComboBox:list");
            if (!string.IsNullOrEmpty(selectedValue)) {
                string displayedValue = string.IsNullOrEmpty(selectedDisplayText) ? selectedValue! : selectedDisplayText!;
                SetOutputAttribute(
                    htmlDoc,
                    input,
                    "value",
                    displayedValue,
                    "ComboBox:selected-display");
                if (!string.IsNullOrEmpty(selectedDisplayText) &&
                    !string.IsNullOrEmpty(selectedInternalValue) &&
                    !string.Equals(selectedInternalValue, selectedDisplayText, StringComparison.Ordinal)) {
                    SetOutputAttribute(
                        htmlDoc,
                        input,
                        "data-word-value",
                        selectedInternalValue!,
                        "ComboBox:selected-internal-value");
                }
                FitTextInputToValue(input, displayedValue);
            }
            ApplyContentControlMetadata(input, comboBox.Alias, comboBox.Tag);
            yield return input;

            var dataList = CreateOutputElement(htmlDoc, "datalist");
            SetOutputAttribute(dataList, "id", listId, "ComboBoxList:id");
            foreach (var item in items) {
                var option = CreateOutputElement(htmlDoc, "option");
                SetOutputAttribute(htmlDoc, option, "value", item.DisplayText, "ComboBoxOption:value");
                SetOutputAttribute(htmlDoc, option, "label", item.DisplayText, "ComboBoxOption:label");
                if (!string.Equals(item.Value, item.DisplayText, StringComparison.Ordinal)) {
                    SetOutputAttribute(htmlDoc, option, "data-word-value", item.Value, "ComboBoxOption:internal-value");
                }
                dataList.AppendChild(option);
            }

            yield return dataList;
        }

        IElement CreateDatePickerInput(IDocument htmlDoc, WordDatePicker datePicker) {
            ReleaseReplacedContentControlContent(htmlDoc, datePicker.SdtRunNode());
            var input = CreateOutputElement(htmlDoc, "input");
            SetOutputAttribute(input, "type", "date", "DatePicker:type");
            SetOutputAttribute(input, "disabled", string.Empty, "DatePicker:disabled");
            if (datePicker.Date.HasValue) {
                SetOutputAttribute(input, "value", datePicker.Date.Value.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture), "DatePicker:value");
            }
            ApplyContentControlMetadata(input, datePicker.Alias, datePicker.Tag);
            return input;
        }

        // The value is the control's whole visible text: every run it holds and any control nested in it, not only its first run.
        IElement CreateStructuredDocumentTagInput(IDocument htmlDoc, WordStructuredDocumentTag structuredDocumentTag, string value) {
            ReleaseReplacedContentControlContent(htmlDoc, structuredDocumentTag.SdtElementNode());
            if (HasLineBreaks(value)) {
                var textArea = CreateOutputElement(htmlDoc, "textarea");
                SetOutputAttribute(textArea, "disabled", string.Empty, "ContentControl:disabled");
                SetOutputText(htmlDoc, textArea, value, "ContentControl:text");
                FitTextAreaToValue(textArea, value);
                ApplyContentControlMetadata(textArea, structuredDocumentTag.Alias, structuredDocumentTag.Tag);
                return textArea;
            }

            var input = CreateOutputElement(htmlDoc, "input");
            SetOutputAttribute(input, "type", "text", "ContentControl:type");
            SetOutputAttribute(input, "disabled", string.Empty, "ContentControl:disabled");
            if (!string.IsNullOrEmpty(value)) {
                SetOutputAttribute(input, "value", value, "ContentControl:value");
                FitTextInputToValue(input, value);
            }
            ApplyContentControlMetadata(input, structuredDocumentTag.Alias, structuredDocumentTag.Tag);
            return input;
        }

        static void ReleaseReplacedContentControlContent(
            IDocument htmlDoc,
            OfficeXmlNode sourceControl) {
            if (sourceControl.IsNone) return;
            ReleaseOutputCharacters(htmlDoc, MeasureOutputContentCharacters(sourceControl));
        }

        // A browser draws a text box 20 characters wide and a text area 20 by 2, whatever they hold, so
        // a longer value is cut off where Word's content control grows to fit its text. size, cols and
        // rows fit the value in any renderer, as near as its average character width allows;
        // field-sizing fits it exactly where it is supported, and max-width keeps a long value from
        // widening the page.
        const string FitToValueStyle = "field-sizing:content;max-width:100%";

        static void FitTextInputToValue(IElement input, string value) {
            SetOutputAttribute(input, "size", TextWidth(value).ToString(CultureInfo.InvariantCulture), "ContentControl:size");
            SetOutputAttribute(input, "style", FitToValueStyle, "ContentControl:style");
        }

        static void FitTextAreaToValue(IElement textArea, string value) {
            string[] lines = value.Split(new[] { "\r\n", "\r", "\n" }, StringSplitOptions.None);
            SetOutputAttribute(textArea, "cols", lines.Max(TextWidth).ToString(CultureInfo.InvariantCulture), "ContentControl:cols");
            SetOutputAttribute(textArea, "rows", lines.Length.ToString(CultureInfo.InvariantCulture), "ContentControl:rows");
            SetOutputAttribute(textArea, "style", FitToValueStyle, "ContentControl:style");
        }

        static int TextWidth(string text) => Math.Max(1, new StringInfo(text).LengthInTextElements);

        static bool HasLineBreaks(string? text) =>
            !string.IsNullOrEmpty(text) && (text!.IndexOf('\n') >= 0 || text.IndexOf('\r') >= 0);

        static void ApplyContentControlMetadata(IElement element, string? alias, string? tag) {
            if (!string.IsNullOrEmpty(alias)) {
                SetOutputAttribute(element, "aria-label", alias!, "ContentControl:aria-label");
            }

            if (!string.IsNullOrEmpty(tag)) {
                SetOutputAttribute(element, "data-tag", tag!, "ContentControl:data-tag");
            }
        }
    }
}
