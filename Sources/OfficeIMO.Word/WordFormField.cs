using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    /// <summary>The kind of a legacy form field.</summary>
    public enum WordFormFieldType {
        /// <summary>A text form field (<c>FORMTEXT</c>).</summary>
        Text,
        /// <summary>A check box form field (<c>FORMCHECKBOX</c>).</summary>
        CheckBox,
        /// <summary>A drop-down form field (<c>FORMDROPDOWN</c>).</summary>
        DropDown
    }

    /// <summary>The kind of value a text form field accepts.</summary>
    public enum WordFormFieldTextType {
        /// <summary>Any text.</summary>
        Regular,
        /// <summary>A number.</summary>
        Number,
        /// <summary>A date.</summary>
        Date,
        /// <summary>The current date, filled in by Word.</summary>
        CurrentDate,
        /// <summary>The current time, filled in by Word.</summary>
        CurrentTime,
        /// <summary>The result of a calculation in the default text.</summary>
        Calculated
    }

    /// <summary>
    /// A legacy form field: a text, check box or drop-down field stored as a <c>FORMTEXT</c>, <c>FORMCHECKBOX</c> or
    /// <c>FORMDROPDOWN</c> field with its <c>w:ffData</c> settings.
    /// </summary>
    /// <remarks>
    /// Find fields with <see cref="WordDocument.FormFields"/> and add them with <see cref="WordParagraph.AddFormField"/>.
    /// Set <see cref="WordSettings.ProtectionType"/> to <see cref="WordDocumentProtectionType.Forms"/> so that readers can fill
    /// the enabled fields and nothing else.
    /// </remarks>
    [PowerForge.Fluent.Fluent]
    public sealed class WordFormField {
        private const int W = WordXml.W;
        private const int MaxNameLength = 20;
        private const int MaxItems = 25;
        internal const string EmptyTextResult = "     ";

        private static readonly OfficeXmlChildOrder DataOrder = WordXml.ChildOrder(W,
            "name", "label", "tabIndex", "enabled", "calcOnExit", "entryMacro", "exitMacro", "helpText", "statusText",
            "checkBox", "ddList", "textInput");
        private static readonly OfficeXmlChildOrder CheckBoxOrder = WordXml.ChildOrder(W, "size", "sizeAuto", "default", "checked");
        private static readonly OfficeXmlChildOrder TextInputOrder = WordXml.ChildOrder(W, "type", "default", "maxLength", "format");
        private static readonly OfficeXmlChildOrder DropDownOrder = WordXml.ChildOrder(W, "result", "default", "listEntry");

        private readonly WordDocument _document;
        private readonly WordField _field;
        private readonly OfficeXmlNode _begin;

        private WordFormField(WordDocument document, WordField field, OfficeXmlNode begin, WordFormFieldType type) {
            _document = document;
            _field = field;
            _begin = document.TrackRetainedNode(begin);
            Type = type;
        }

        /// <summary>Gets the kind of the form field.</summary>
        public WordFormFieldType Type { get; }

        /// <summary>Gets the underlying field.</summary>
        public WordField Field => _field;

        private OfficeXmlNode Data => _document.ReadRetainedNode(_begin).WChild("ffData");

        /// <summary>
        /// Gets or sets the field name, which is also the name of the bookmark Word keeps around the field. Names are up to 20 characters.
        /// </summary>
        public string? Name {
            get => Data.WChild("name").WVal();
            set {
                ValidateName(value);
                string? previous = Name;
                Edit().GetOrAddChild(W, "name", DataOrder).SetAttribute(W, "val", value ?? string.Empty);
                OfficeXmlNode bookmark = FindBookmark(previous);
                if (bookmark.Exists) {
                    if (string.IsNullOrEmpty(value)) RemoveBookmark(bookmark);
                    else bookmark.SetAttribute(W, "name", value);
                }
            }
        }

        /// <summary>Gets or sets whether the reader can change the field while the document is protected for forms.</summary>
        public bool Enabled {
            get => ReadOnOff(Data.WChild("enabled"), whenMissing: true);
            set => Edit().GetOrAddChild(W, "enabled", DataOrder).SetAttribute(W, "val", value ? null : "0");
        }

        /// <summary>Gets or sets whether Word updates the document's fields when the reader leaves this field.</summary>
        public bool CalculateOnExit {
            get => ReadOnOff(Data.WChild("calcOnExit"), whenMissing: false);
            set {
                OfficeXmlNode data = Edit();
                if (value) data.GetOrAddChild(W, "calcOnExit", DataOrder).SetAttribute(W, "val", null);
                else data.RemoveChildren(W, "calcOnExit");
            }
        }

        // ---- Text fields ----

        /// <summary>Gets or sets the kind of value a text field accepts.</summary>
        /// <exception cref="InvalidOperationException">The field is not a text field.</exception>
        public WordFormFieldTextType TextType {
            get => TextInput().WChild("type").WVal() switch {
                "number" => WordFormFieldTextType.Number,
                "date" => WordFormFieldTextType.Date,
                "currentDate" => WordFormFieldTextType.CurrentDate,
                "currentTime" => WordFormFieldTextType.CurrentTime,
                "calculated" => WordFormFieldTextType.Calculated,
                _ => WordFormFieldTextType.Regular
            };
            set {
                string? token = value switch {
                    WordFormFieldTextType.Regular => null,
                    WordFormFieldTextType.Number => "number",
                    WordFormFieldTextType.Date => "date",
                    WordFormFieldTextType.CurrentDate => "currentDate",
                    WordFormFieldTextType.CurrentTime => "currentTime",
                    WordFormFieldTextType.Calculated => "calculated",
                    _ => throw new ArgumentOutOfRangeException(nameof(value), value, "Unknown text form field type.")
                };
                SetValueChild(EditTextInput(), "type", token, TextInputOrder);
            }
        }

        /// <summary>
        /// Gets or sets the default text of a text field. While the field still shows its previous default, it shows the new one.
        /// </summary>
        /// <exception cref="InvalidOperationException">The field is not a text field.</exception>
        public string? DefaultText {
            get => TextInput().WChild("default").WVal();
            set {
                string? previous = DefaultText;
                string current = _field.Text;
                SetValueChild(EditTextInput(), "default", string.IsNullOrEmpty(value) ? null : value, TextInputOrder);
                if (current == (previous ?? EmptyTextResult) || current == EmptyTextResult || current.Length == 0) {
                    _field.SetResultText(string.IsNullOrEmpty(value) ? EmptyTextResult : value!);
                }
            }
        }

        /// <summary>Gets or sets the maximum number of characters of a text field; <c>0</c> means no limit.</summary>
        /// <exception cref="InvalidOperationException">The field is not a text field.</exception>
        public int MaxLength {
            get => int.TryParse(TextInput().WChild("maxLength").WVal(), NumberStyles.Integer, CultureInfo.InvariantCulture, out int length) ? length : 0;
            set {
                if (value < 0) throw new ArgumentOutOfRangeException(nameof(value), value, "The maximum length cannot be negative.");
                SetValueChild(EditTextInput(), "maxLength", value == 0 ? null : value.ToString(CultureInfo.InvariantCulture), TextInputOrder);
            }
        }

        /// <summary>
        /// Gets or sets the format Word applies to a text field: <c>UPPERCASE</c>, <c>LOWERCASE</c>, <c>FIRST CAPITAL</c> or
        /// <c>TITLE CASE</c> for regular text, a number picture such as <c>0.00</c> for numbers, or a date picture such as
        /// <c>dd/MM/yyyy</c> for dates.
        /// </summary>
        /// <exception cref="InvalidOperationException">The field is not a text field.</exception>
        public string? TextFormat {
            get => TextInput().WChild("format").WVal();
            set => SetValueChild(EditTextInput(), "format", string.IsNullOrEmpty(value) ? null : value, TextInputOrder);
        }

        /// <summary>
        /// Gets or sets the text a text field shows. Setting the text applies <see cref="TextFormat"/> the way Word does when
        /// the reader leaves the field: case for regular text, the number picture for numbers and the date picture for dates.
        /// An empty value shows the empty field placeholder.
        /// </summary>
        /// <exception cref="InvalidOperationException">The field is not a text field.</exception>
        /// <exception cref="ArgumentException">The text is longer than <see cref="MaxLength"/>, or is not a number or date the field type requires.</exception>
        public string Text {
            get {
                TextInput();
                string text = _field.Text;
                return text == EmptyTextResult ? string.Empty : text;
            }
            set {
                value ??= string.Empty;
                int maxLength = MaxLength;
                if (maxLength > 0 && value.Length > maxLength) {
                    throw new ArgumentException($"The text is longer than the field's maximum of {maxLength} characters.", nameof(value));
                }
                string formatted = value.Length == 0 ? EmptyTextResult : ApplyFormat(value, TextType, TextFormat);
                EditTextInput();
                _field.SetResultText(formatted);
            }
        }

        // ---- Check boxes ----

        /// <summary>Gets or sets whether a check box is checked.</summary>
        /// <exception cref="InvalidOperationException">The field is not a check box.</exception>
        public bool IsChecked {
            get {
                OfficeXmlNode checkBox = CheckBox();
                OfficeXmlNode state = checkBox.WChild("checked");
                return state.Exists ? ReadOnOff(state, whenMissing: true) : ReadOnOff(checkBox.WChild("default"), whenMissing: false);
            }
            set => EditCheckBox().GetOrAddChild(W, "checked", CheckBoxOrder).SetAttribute(W, "val", value ? null : "0");
        }

        /// <summary>Gets or sets whether a check box is checked by default.</summary>
        /// <exception cref="InvalidOperationException">The field is not a check box.</exception>
        public bool DefaultChecked {
            get => ReadOnOff(CheckBox().WChild("default"), whenMissing: false);
            set => EditCheckBox().GetOrAddChild(W, "default", CheckBoxOrder).SetAttribute(W, "val", value ? "1" : "0");
        }

        /// <summary>
        /// Gets or sets the size of a check box; <see langword="null"/> sizes it with the surrounding text.
        /// </summary>
        /// <exception cref="InvalidOperationException">The field is not a check box.</exception>
        public OfficeLength? CheckBoxSize {
            get => int.TryParse(CheckBox().WChild("size").WVal(), NumberStyles.Integer, CultureInfo.InvariantCulture, out int halfPoints)
                ? OfficeLength.Points(halfPoints / 2.0) : null;
            set {
                OfficeXmlNode checkBox = EditCheckBox();
                checkBox.RemoveChildren(W, "size");
                checkBox.RemoveChildren(W, "sizeAuto");
                if (value is { } size) {
                    int halfPoints = (int)Math.Round(size.ToPoints() * 2, MidpointRounding.AwayFromZero);
                    if (halfPoints <= 0) throw new ArgumentOutOfRangeException(nameof(value), value, "The check box size must be positive.");
                    checkBox.AddOrdered(W, "size", CheckBoxOrder).SetAttribute(W, "val", halfPoints.ToString(CultureInfo.InvariantCulture));
                } else {
                    checkBox.AddOrdered(W, "sizeAuto", CheckBoxOrder);
                }
            }
        }

        // ---- Drop-down lists ----

        /// <summary>Gets or sets the entries of a drop-down field, up to 25. Setting entries selects the first one.</summary>
        /// <exception cref="InvalidOperationException">The field is not a drop-down field.</exception>
        public IReadOnlyList<string> Items {
            get => DropDown().Children(W, "listEntry").ToList().Select(entry => entry.WVal() ?? string.Empty).ToList();
            set {
                ArgumentNullException.ThrowIfNull(value);
                if (value.Count > MaxItems) throw new ArgumentException($"A drop-down form field holds at most {MaxItems} entries.", nameof(value));
                OfficeXmlNode list = EditDropDown();
                list.RemoveChildren(W, "listEntry");
                list.RemoveChildren(W, "result");
                list.RemoveChildren(W, "default");
                foreach (string item in value) {
                    list.Append(list.CreateElement(W, "listEntry")).SetAttribute(W, "val", item ?? string.Empty);
                }
            }
        }

        /// <summary>Gets or sets the index of the selected entry of a drop-down field.</summary>
        /// <exception cref="InvalidOperationException">The field is not a drop-down field.</exception>
        public int SelectedIndex {
            get {
                OfficeXmlNode list = DropDown();
                OfficeXmlNode result = list.WChild("result");
                return ReadIndex(result.Exists ? result : list.WChild("default"));
            }
            set => SetIndex("result", value);
        }

        /// <summary>Gets the selected entry of a drop-down field, or <see langword="null"/> when it has no entries.</summary>
        /// <exception cref="InvalidOperationException">The field is not a drop-down field.</exception>
        public string? SelectedItem {
            get {
                IReadOnlyList<string> items = Items;
                int index = SelectedIndex;
                return index >= 0 && index < items.Count ? items[index] : null;
            }
        }

        /// <summary>Gets or sets the index of the entry a drop-down field selects by default.</summary>
        /// <exception cref="InvalidOperationException">The field is not a drop-down field.</exception>
        public int DefaultIndex {
            get => ReadIndex(DropDown().WChild("default"));
            set => SetIndex("default", value);
        }

        /// <summary>Removes the field and the bookmark that carries its name.</summary>
        public void Remove() {
            OfficeXmlNode bookmark = FindBookmark(Name);
            if (bookmark.Exists) RemoveBookmark(bookmark);
            _field.Remove();
        }

        // ---- Helpers ----

        private static int ReadIndex(OfficeXmlNode element) =>
            int.TryParse(element.WVal(), NumberStyles.Integer, CultureInfo.InvariantCulture, out int index) && index >= 0 ? index : 0;

        private void SetIndex(string name, int value) {
            int count = Items.Count;
            if (value < 0 || value >= Math.Max(count, 1)) {
                throw new ArgumentOutOfRangeException(nameof(value), value, "The index does not match an entry of the drop-down field.");
            }
            EditDropDown().GetOrAddChild(W, name, DropDownOrder).SetAttribute(W, "val", value.ToString(CultureInfo.InvariantCulture));
        }

        private static bool ReadOnOff(OfficeXmlNode element, bool whenMissing) =>
            element.IsNone ? whenMissing : WordXml.ParseOnOff(element.WVal()) != false;

        private static void SetValueChild(OfficeXmlNode parent, string name, string? value, OfficeXmlChildOrder order) {
            if (value == null) parent.RemoveChildren(W, name);
            else parent.GetOrAddChild(W, name, order).SetAttribute(W, "val", value);
        }

        private OfficeXmlNode TextInput() => TypedData(WordFormFieldType.Text, "textInput", "a text");
        private OfficeXmlNode CheckBox() => TypedData(WordFormFieldType.CheckBox, "checkBox", "a check box");
        private OfficeXmlNode DropDown() => TypedData(WordFormFieldType.DropDown, "ddList", "a drop-down");

        private OfficeXmlNode TypedData(WordFormFieldType type, string name, string description) {
            if (Type != type) throw new InvalidOperationException($"The form field is not {description} field.");
            return Data.WChild(name);
        }

        private OfficeXmlNode EditTextInput() => EditTyped(WordFormFieldType.Text, "textInput", "a text");
        private OfficeXmlNode EditCheckBox() => EditTyped(WordFormFieldType.CheckBox, "checkBox", "a check box");
        private OfficeXmlNode EditDropDown() => EditTyped(WordFormFieldType.DropDown, "ddList", "a drop-down");

        private OfficeXmlNode EditTyped(WordFormFieldType type, string name, string description) {
            if (Type != type) throw new InvalidOperationException($"The form field is not {description} field.");
            return Edit().GetOrAddChild(W, name, DataOrder);
        }

        private OfficeXmlNode Edit() {
            if (_document.IsDisposed) throw new ObjectDisposedException(nameof(WordDocument));
            if (_document._ownedModel is { } model) {
                WordOwnedEdits.PrepareBodyEdit(model);
                model.MarkChanged();
            }
            OfficeXmlNode begin = _document.ReadRetainedNode(_begin);
            OfficeXmlNode data = begin.WChild("ffData");
            return data.Exists ? data : begin.Append(begin.CreateElement(W, "ffData"));
        }

        private static void ValidateName(string? name) {
            if (name != null && name.Length > MaxNameLength) {
                throw new ArgumentException($"Form field names are limited to {MaxNameLength} characters.", nameof(name));
            }
        }

        /// <summary>Finds the bookmark Word keeps around the field: a start with the field's name just before the field.</summary>
        private OfficeXmlNode FindBookmark(string? name) {
            if (string.IsNullOrEmpty(name)) return default;
            OfficeXmlNode run = _document.ReadRetainedNode(_begin).Parent;
            for (OfficeXmlNode sibling = run.PreviousSibling; sibling.Exists; sibling = sibling.PreviousSibling) {
                if (sibling.Is(W, "bookmarkStart") && sibling.WAttr("name") == name) return sibling;
                if (!sibling.Is(W, "bookmarkStart") && !sibling.Is(W, "bookmarkEnd")) break;
            }
            return default;
        }

        private static void RemoveBookmark(OfficeXmlNode start) {
            string? id = start.WAttr("id");
            OfficeXmlNode paragraph = start.Parent;
            foreach (OfficeXmlNode node in paragraph.Children(W, "bookmarkEnd").ToList()) {
                if (node.WAttr("id") == id) {
                    node.Remove();
                    break;
                }
            }
            start.Remove();
        }

        private static string ApplyFormat(string value, WordFormFieldTextType type, string? format) {
            switch (type) {
                case WordFormFieldTextType.Number:
                    if (!decimal.TryParse(value, NumberStyles.Number, CultureInfo.InvariantCulture, out decimal number)) {
                        throw new ArgumentException("The field accepts numbers only.", nameof(value));
                    }
                    if (string.IsNullOrEmpty(format)) return value;
                    try {
                        return number.ToString(format, CultureInfo.InvariantCulture);
                    } catch (FormatException) {
                        return value;
                    }
                case WordFormFieldTextType.Date:
                    if (!DateTime.TryParse(value, CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTime date)) {
                        throw new ArgumentException("The field accepts dates only.", nameof(value));
                    }
                    if (string.IsNullOrEmpty(format)) return value;
                    try {
                        return date.ToString(format!.Replace("AM/PM", "tt").Replace("am/pm", "tt"), CultureInfo.InvariantCulture);
                    } catch (FormatException) {
                        return value;
                    }
                case WordFormFieldTextType.Regular:
                    return format?.ToUpperInvariant() switch {
                        "UPPERCASE" => value.ToUpperInvariant(),
                        "LOWERCASE" => value.ToLowerInvariant(),
                        "FIRST CAPITAL" => char.ToUpperInvariant(value[0]) + value.Substring(1),
                        "TITLE CASE" => CultureInfo.InvariantCulture.TextInfo.ToTitleCase(value),
                        _ => value
                    };
                default:
                    return value;
            }
        }

        // ---- Discovery and authoring ----

        internal static WordFormFieldType? TypeOf(string instruction) {
            string code = instruction.Trim();
            int space = code.IndexOfAny(new[] { ' ', '\t' });
            if (space >= 0) code = code.Substring(0, space);
            return code.ToUpperInvariant() switch {
                "FORMTEXT" => WordFormFieldType.Text,
                "FORMCHECKBOX" => WordFormFieldType.CheckBox,
                "FORMDROPDOWN" => WordFormFieldType.DropDown,
                _ => null
            };
        }

        internal static List<WordFormField> Collect(WordDocument document, IEnumerable<OfficeXmlNode> roots) {
            var fields = new List<WordFormField>();
            foreach (OfficeXmlNode root in roots) {
                if (root.IsNone) continue;
                foreach (OfficeXmlNode paragraph in root.DescendantElements(excludeUnknownContent: true)) {
                    if (!paragraph.Is(W, "p") || !paragraph.IsModelElement()) continue;
                    CollectParagraph(document, paragraph, fields);
                }
            }
            return fields;
        }

        private static void CollectParagraph(WordDocument document, OfficeXmlNode paragraph, List<WordFormField> fields) {
            List<OfficeXmlNode> runs = new();
            foreach (OfficeXmlNode run in paragraph.DescendantElements(excludeUnknownContent: true)) {
                if (run.Is(W, "r") && run.IsModelElement() && run.AncestorOrSelf(W, "p") == paragraph) runs.Add(run);
            }
            for (int index = 0; index < runs.Count; index++) {
                OfficeXmlNode begin = runs[index].WChild("fldChar");
                if (begin.IsNone || begin.WAttr("fldCharType") != "begin") continue;
                int depth = 0;
                bool inInstruction = true;
                var instruction = new System.Text.StringBuilder();
                var fieldRuns = new List<OfficeXmlNode>();
                for (int next = index; next < runs.Count; next++) {
                    OfficeXmlNode run = runs[next];
                    fieldRuns.Add(run);
                    string? marker = run.WChild("fldChar").WAttr("fldCharType");
                    if (marker == "begin") depth++;
                    else if (marker == "separate" && depth == 1) inInstruction = false;
                    else if (marker == "end" && --depth == 0) break;
                    if (inInstruction && depth == 1) instruction.Append(run.WChild("instrText").InnerText);
                }
                if (depth != 0 || TypeOf(instruction.ToString()) is not { } type) continue;
                var field = new WordField(document, paragraph, default, fieldRuns);
                fields.Add(new WordFormField(document, field, begin, type));
            }
        }

        internal static WordFormField Add(WordParagraph paragraph, WordFormFieldType type, string name) {
            if (string.IsNullOrEmpty(name)) throw new ArgumentException("A form field needs a name.", nameof(name));
            ValidateName(name);
            string keyword = type switch {
                WordFormFieldType.Text => "FORMTEXT",
                WordFormFieldType.CheckBox => "FORMCHECKBOX",
                WordFormFieldType.DropDown => "FORMDROPDOWN",
                _ => throw new ArgumentOutOfRangeException(nameof(type), type, "Unknown form field type.")
            };
            WordDocument document = paragraph._document;
            OfficeXmlNode parent = paragraph.EditParagraphForField();
            string bookmarkId = document.GetNextBookmarkId().ToString(CultureInfo.InvariantCulture);
            OfficeXmlNode bookmarkStart = parent.Append(parent.CreateElement(W, "bookmarkStart"));
            bookmarkStart.SetAttribute(W, "id", bookmarkId);
            bookmarkStart.SetAttribute(W, "name", name);

            var runs = new List<OfficeXmlNode>(5);
            OfficeXmlNode beginRun = AppendRun(parent);
            OfficeXmlNode begin = beginRun.Append(beginRun.CreateElement(W, "fldChar"));
            begin.SetAttribute(W, "fldCharType", "begin");
            OfficeXmlNode data = begin.Append(begin.CreateElement(W, "ffData"));
            data.AddOrdered(W, "name", DataOrder).SetAttribute(W, "val", name);
            data.AddOrdered(W, "enabled", DataOrder);
            data.AddOrdered(W, "calcOnExit", DataOrder).SetAttribute(W, "val", "0");
            switch (type) {
                case WordFormFieldType.Text:
                    data.AddOrdered(W, "textInput", DataOrder);
                    break;
                case WordFormFieldType.CheckBox:
                    OfficeXmlNode checkBox = data.AddOrdered(W, "checkBox", DataOrder);
                    checkBox.AddOrdered(W, "sizeAuto", CheckBoxOrder);
                    checkBox.AddOrdered(W, "default", CheckBoxOrder).SetAttribute(W, "val", "0");
                    break;
                default:
                    data.AddOrdered(W, "ddList", DataOrder);
                    break;
            }
            runs.Add(beginRun);

            OfficeXmlNode instructionRun = AppendRun(parent);
            OfficeXmlNode instruction = instructionRun.Append(instructionRun.CreateElement(W, "instrText"));
            instruction.SetInnerText(" " + keyword + " ");
            instruction.SetAttribute(OfficeXmlNamespaces.Xml, "space", "preserve");
            runs.Add(instructionRun);

            if (type == WordFormFieldType.Text) {
                runs.Add(AppendMarker(parent, "separate"));
                OfficeXmlNode resultRun = AppendRun(parent);
                OfficeXmlNode text = resultRun.Append(resultRun.CreateElement(W, "t"));
                text.SetInnerText(EmptyTextResult);
                text.SetAttribute(OfficeXmlNamespaces.Xml, "space", "preserve");
                runs.Add(resultRun);
            }
            runs.Add(AppendMarker(parent, "end"));
            parent.Append(parent.CreateElement(W, "bookmarkEnd")).SetAttribute(W, "id", bookmarkId);

            if (parent.Tree != null && document._ownedModel is { } model) {
                if (ReferenceEquals(model.Document, parent.Tree)) model.NoteBodyFieldAdded();
                model.MarkChanged();
            }
            var field = new WordField(document, parent, default, runs);
            field.SetAuthoringParagraph(paragraph);
            paragraph.RememberAuthoredField(field);
            return new WordFormField(document, field, begin, type);

            static OfficeXmlNode AppendRun(OfficeXmlNode container) => container.Append(container.CreateElement(W, "r"));

            static OfficeXmlNode AppendMarker(OfficeXmlNode container, string kind) {
                OfficeXmlNode run = AppendRun(container);
                run.Append(run.CreateElement(W, "fldChar")).SetAttribute(W, "fldCharType", kind);
                return run;
            }
        }
    }
}
