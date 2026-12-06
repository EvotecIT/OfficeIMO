using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;


/// <summary>Represents a dropdown list content control within a paragraph.</summary>
[PowerForge.Fluent.Fluent, PowerForge.Fluent.FluentScope]
public sealed class WordDropDownList : WordElement {
    private readonly WordDocument _document;
    private readonly OfficeXmlNode _node;
    internal OfficeXmlNode Node => _document.ReadRetainedNode(_node);
    private OfficeXmlNode List => Node.WChild("sdtPr").WChild("dropDownList");

    internal WordDropDownList(WordDocument document, OfficeXmlNode control) {
        _document = document;
        _node = _document.TrackRetainedNode(control);
    }

    /// <summary>Gets the native text stored inside the control.</summary>
    public string? Text => WordStructuredDocumentTag.ReadText(Node);

    /// <summary>Gets the display texts of all list items.</summary>
    public IReadOnlyList<string> Items => WordContentControlListItems.DisplayItems(List);

    internal IReadOnlyList<(string Value, string DisplayText)> ExportItems =>
        WordContentControlListItems.GetExportItems(List);

    internal void SetImportedItems(IReadOnlyList<(string Value, string DisplayText)> items, int selectedIndex) =>
        WordContentControlListItems.SetImportedItems(_document, Node, RequireList(), items, selectedIndex);

    /// <summary>Gets the selected item's internal value, or selects an item by display text or internal value.</summary>
    public string? SelectedValue {
        get => List.WAttr("lastValue") ?? WordContentControlListItems.ReadSelectedText(Node);
        set {
            OfficeXmlNode list = RequireList();
            OfficeXmlNode selected = default;
            if (!string.IsNullOrEmpty(value)) {
                selected = list.WElements("listItem").FirstOrDefault(item =>
                    string.Equals(item.WAttr("displayText"), value, StringComparison.OrdinalIgnoreCase));
                if (selected.IsNone) selected = list.WElements("listItem").FirstOrDefault(item =>
                    string.Equals(item.WAttr("value"), value, StringComparison.OrdinalIgnoreCase));
                if (selected.IsNone)
                    throw new ArgumentException("The selected dropdown list value must match one of the provided items.", nameof(value));
            }

            list.SetAttribute(WordXml.W, "lastValue", selected.WAttr("value") ?? selected.WAttr("displayText"));
            WordStructuredDocumentTag.WriteText(_document, Node, selected.WAttr("displayText") ?? selected.WAttr("value") ?? string.Empty);
        }
    }

    internal bool TryGetSelectedInternalValue(out string value) {
        string? selected = List.WAttr("lastValue");
        value = selected ?? string.Empty;
        return selected != null;
    }

    /// <summary>Gets or sets the tag value for this dropdown list control.</summary>
    public string? Tag {
        get => WordStructuredDocumentTag.ReadTag(Node);
        set => WordStructuredDocumentTag.WriteTag(_document, Node, value);
    }

    /// <summary>Gets the alias associated with this dropdown list control.</summary>
    public string? Alias => WordStructuredDocumentTag.ReadAlias(Node);

    /// <summary>Removes the dropdown list from the paragraph.</summary>
    public void Remove() => WordStructuredDocumentTag.Remove(_document, Node);

    private OfficeXmlNode RequireList() {
        OfficeXmlNode list = List;
        if (list.IsNone) throw new InvalidOperationException("Dropdown list properties are missing from the structured document tag.");
        return list;
    }
}

internal static class WordContentControlListItems {
    internal static IReadOnlyList<string> DisplayItems(OfficeXmlNode list) =>
        list.WElements("listItem").Select(item => item.WAttr("displayText") ?? item.WAttr("value") ?? string.Empty).ToList();

    internal static IReadOnlyList<(string Value, string DisplayText)> GetExportItems(OfficeXmlNode list) =>
        list.WElements("listItem").Select(item => (
            item.WAttr("value") ?? item.WAttr("displayText") ?? string.Empty,
            item.WAttr("displayText") ?? item.WAttr("value") ?? string.Empty)).ToList();

    internal static string? ReadSelectedText(OfficeXmlNode control) =>
        WordFieldInventory.EnumerateFieldContent(control.WChild("sdtContent"))
            .FirstOrDefault(element => element.IsW("t")) is { IsNone: false } selected ? selected.InnerText : null;

    internal static void SetImportedItems(WordDocument document, OfficeXmlNode control, OfficeXmlNode list,
        IReadOnlyList<(string Value, string DisplayText)> items, int selectedIndex) {
        if (selectedIndex < -1 || selectedIndex >= items.Count) throw new ArgumentOutOfRangeException(nameof(selectedIndex));
        list.RemoveChildren(WordXml.W, "listItem");
        foreach ((string value, string label) in items) {
            OfficeXmlNode item = WordParagraph.InsertBeforeTerminalExtension(list, list.CreateElement(WordXml.W, "listItem"));
            item.SetAttribute(WordXml.W, "displayText", label);
            item.SetAttribute(WordXml.W, "value", value);
        }
        list.SetAttribute(WordXml.W, "lastValue", selectedIndex < 0 ? null : items[selectedIndex].Value);
        WordStructuredDocumentTag.WriteText(document, control, selectedIndex < 0 ? string.Empty : items[selectedIndex].DisplayText);
    }
}
