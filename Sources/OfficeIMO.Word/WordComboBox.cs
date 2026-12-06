using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

/// <summary>Represents a combo box content control within a paragraph.</summary>
[PowerForge.Fluent.Fluent, PowerForge.Fluent.FluentScope]
public sealed class WordComboBox : WordElement {
    private readonly WordDocument _document;
    private readonly OfficeXmlNode _node;
    internal OfficeXmlNode Node => _document.ReadRetainedNode(_node);
    private OfficeXmlNode List => Node.WChild("sdtPr").WChild("comboBox");

    internal WordComboBox(WordDocument document, OfficeXmlNode control) {
        _document = document;
        _node = _document.TrackRetainedNode(control);
    }

    /// <summary>Gets the native text stored inside the control.</summary>
    public string? Text => WordStructuredDocumentTag.ReadText(Node);

    /// <summary>Gets the display texts of all combo box items.</summary>
    public IReadOnlyList<string> Items => WordContentControlListItems.DisplayItems(List);

    internal IReadOnlyList<(string Value, string DisplayText)> ExportItems =>
        WordContentControlListItems.GetExportItems(List);

    internal void SetImportedItems(IReadOnlyList<(string Value, string DisplayText)> items, int selectedIndex) =>
        WordContentControlListItems.SetImportedItems(_document, Node, RequireList(), items, selectedIndex);

    /// <summary>Gets or sets the currently selected value displayed by the combo box.</summary>
    public string? SelectedValue {
        get {
            string? value = List.WAttr("lastValue");
            return string.IsNullOrEmpty(value) ? WordContentControlListItems.ReadSelectedText(Node) : value;
        }
        set {
            OfficeXmlNode list = RequireList();
            if (!string.IsNullOrEmpty(value) && !list.WElements("listItem").Any(item =>
                string.Equals(item.WAttr("value"), value, StringComparison.OrdinalIgnoreCase) ||
                string.Equals(item.WAttr("displayText"), value, StringComparison.OrdinalIgnoreCase))) {
                throw new ArgumentException("The selected combo box value must match one of the provided items.", nameof(value));
            }
            list.SetAttribute(WordXml.W, "lastValue", string.IsNullOrEmpty(value) ? null : value);
            WordStructuredDocumentTag.WriteText(_document, Node, value ?? string.Empty);
        }
    }

    /// <summary>Gets or sets the tag value for this combo box control.</summary>
    public string? Tag {
        get => WordStructuredDocumentTag.ReadTag(Node);
        set => WordStructuredDocumentTag.WriteTag(_document, Node, value);
    }

    /// <summary>Gets the alias associated with this combo box control.</summary>
    public string? Alias => WordStructuredDocumentTag.ReadAlias(Node);

    /// <summary>Removes the combo box from the paragraph.</summary>
    public void Remove() => WordStructuredDocumentTag.Remove(_document, Node);

    private OfficeXmlNode RequireList() {
        OfficeXmlNode list = List;
        if (list.IsNone) throw new InvalidOperationException("Combo box properties are missing from the structured document tag.");
        return list;
    }
}
