using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public partial class WordDocument {
        /// <summary>
        /// Checks the same mapped controls used by form filling without applying values.
        /// Locks on ancestors protect their entire content; replacement operations also
        /// must preserve locked controls nested inside the content they remove.
        /// </summary>
        private IEnumerable<WordContentControlFormIssue> GetFormControlLockIssues(
            IReadOnlyDictionary<string, object?> values, WordContentControlFormKey keyMode) {
            foreach (var control in EnumerateFormLockTargets()) {
                if (!TryGetFormValueByKeys(values, GetFormKeys(keyMode, control.Tag, control.Alias), out _, out string? key)
                    || control.Element.IsNone) {
                    continue;
                }

                bool contentLocked = IsFormContentLocked(control.Element)
                    || control.Element.Ancestors().Any(IsFormContentLocked);
                bool nestedControlLocked = control.ReplacesContent
                    && WordFieldInventory.EnumerateFieldContent(control.Element).Any(IsFormControlLocked);
                if (contentLocked || nestedControlLocked) {
                    yield return new WordContentControlFormIssue(
                        WordContentControlFormIssueKind.LockedControl,
                        key,
                        control.ControlType,
                        $"The {control.ControlType} content control '{key}' cannot be filled because "
                            + (contentLocked ? "its content is locked." : "replacing its content would remove a locked nested control."));
                }
            }
        }

        private IEnumerable<(OfficeXmlNode Element, string? Tag, string? Alias, string ControlType, bool ReplacesContent)> EnumerateFormLockTargets() {
            foreach (WordCheckBox control in CheckBoxes)
                yield return (control.Node, control.Tag, control.Alias, "Checkbox", false);
            foreach (WordDatePicker control in DatePickers)
                yield return (control.Node, control.Tag, control.Alias, "Date picker", false);
            foreach (WordDropDownList control in DropDownLists)
                yield return (control.Node, control.Tag, control.Alias, "Dropdown list", false);
            foreach (WordComboBox control in ComboBoxes)
                yield return (control.Node, control.Tag, control.Alias, "Combo box", false);
            foreach (WordPictureControl control in PictureControls)
                yield return (control.Node, control.Tag, control.Alias, "Picture control", true);
            foreach (WordRepeatingSection control in RepeatingSections)
                yield return (control.Node, control.Tag, control.Alias, "Repeating section", true);

            HashSet<OfficeXmlNode> specializedElements = GetSpecializedStructuredDocumentTagElements();
            foreach (WordStructuredDocumentTag control in StructuredDocumentTags) {
                if (!IsSpecializedStructuredDocumentTag(control, specializedElements)) {
                    yield return (control.Node, control.Tag, control.Alias, "Structured document tag", false);
                }
            }
        }

        private static bool IsFormContentLocked(OfficeXmlNode element) {
            string? value = GetFormControlLockValue(element);
            return value == "contentLocked" || value == "sdtContentLocked";
        }

        private static bool IsFormControlLocked(OfficeXmlNode element) {
            string? value = GetFormControlLockValue(element);
            return value == "sdtLocked" || value == "contentLocked" || value == "sdtContentLocked";
        }

        private static string? GetFormControlLockValue(OfficeXmlNode element) =>
            element.IsW("sdt") ? element.WChild("sdtPr").WChild("lock").WVal() : null;
    }
}
