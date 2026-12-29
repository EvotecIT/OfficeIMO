using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public partial class WordParagraph {
        private OfficeXmlNode _inlineControl;
        internal OfficeXmlNode InlineControl {
            get => _document?.ReadRetainedNode(_inlineControl) ?? _inlineControl;
            private set => _inlineControl = _document?.TrackRetainedNode(value) ?? value;
        }
        private OfficeXmlNode InlineControlProperties => InlineControl.WChild("sdtPr");

        internal static WordParagraph WrapContentControl(WordDocument document, OfficeXmlNode paragraph, OfficeXmlNode control) {
            WordParagraph view = Wrap(document, paragraph);
            view.InlineControl = control;
            return view;
        }

        /// <summary>Gets the structured document tag contained in this paragraph, if present.</summary>
        public WordStructuredDocumentTag? StructuredDocumentTag => InlineControl.IsNone
            ? null : new WordStructuredDocumentTag(_document, InlineControl, WordStructuredDocumentTag.IsBlockNode(InlineControl));

        /// <summary>Gets the checkbox contained in this paragraph, if present.</summary>
        public WordCheckBox? CheckBox => InlineControlProperties.Elements(WordXml.W14, "checkbox").Any()
            ? new WordCheckBox(_document, InlineControl) : null;

        /// <summary>Gets the date picker contained in this paragraph, if present.</summary>
        public WordDatePicker? DatePicker => InlineControlProperties.WChild("date").IsNone
            ? null : new WordDatePicker(_document, InlineControl);

        /// <summary>Gets the dropdown list contained in this paragraph, if present.</summary>
        public WordDropDownList? DropDownList => InlineControlProperties.WChild("dropDownList").IsNone
            ? null : new WordDropDownList(_document, InlineControl);

        /// <summary>Gets the combo box contained in this paragraph, if present.</summary>
        public WordComboBox? ComboBox => InlineControlProperties.WChild("comboBox").IsNone
            ? null : new WordComboBox(_document, InlineControl);

        /// <summary>Gets the picture content control contained in this paragraph, if present.</summary>
        public WordPictureControl? PictureControl => InlineControlProperties.WChild("picture").IsNone
            ? null : new WordPictureControl(this, InlineControl);

        /// <summary>Gets the repeating section contained in this paragraph, if present.</summary>
        public WordRepeatingSection? RepeatingSection => InlineControlProperties.Elements(WordXml.W15, "repeatingSection").Any()
            ? new WordRepeatingSection(_document, InlineControl) : null;

        /// <summary>
        /// Gets a value indicating whether the paragraph holds a structured document tag.
        /// </summary>
        public bool IsStructuredDocumentTag => StructuredDocumentTag is not null;

        /// <summary>
        /// Gets a value indicating whether the paragraph contains a checkbox control.
        /// </summary>
        public bool IsCheckBox => CheckBox is not null;


        /// <summary>
        /// Gets a value indicating whether the paragraph contains a date picker control.
        /// </summary>
        public bool IsDatePicker => DatePicker is not null;

        /// <summary>
        /// Gets a value indicating whether the paragraph contains a dropdown list control.
        /// </summary>
        public bool IsDropDownList => DropDownList is not null;

        /// <summary>
        /// Gets a value indicating whether the paragraph contains a combo box control.
        /// </summary>
        public bool IsComboBox => ComboBox is not null;

        /// <summary>
        /// Gets a value indicating whether the paragraph contains a picture control.
        /// </summary>
        public bool IsPictureControl => PictureControl is not null;

        /// <summary>
        /// Gets a value indicating whether the paragraph contains a repeating section control.
        /// </summary>
        public bool IsRepeatingSection => RepeatingSection is not null;
    }
}
