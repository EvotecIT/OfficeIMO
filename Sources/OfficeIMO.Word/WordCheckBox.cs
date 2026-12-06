using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

/// <summary>Represents a checkbox content control within a paragraph.</summary>
[PowerForge.Fluent.Fluent, PowerForge.Fluent.FluentScope]
public sealed class WordCheckBox : WordElement {
    internal const string SymbolFont = "MS Gothic";
    internal const string CheckedSymbol = "☑";
    internal const string UncheckedSymbol = "☐";
    internal const string CheckedStateValue = "2611";
    internal const string UncheckedStateValue = "2610";

    private readonly WordDocument _document;
    private readonly OfficeXmlNode _node;
    internal OfficeXmlNode Node => _document.ReadRetainedNode(_node);
    private OfficeXmlNode CheckBox => Node.WChild("sdtPr").Elements(WordXml.W14, "checkbox").FirstOrDefault();

    internal WordCheckBox(WordDocument document, OfficeXmlNode control) {
        _document = document;
        _node = _document.TrackRetainedNode(control);
    }

    /// <summary>Gets the native text stored inside the control.</summary>
    public string? Text => WordStructuredDocumentTag.ReadText(Node);

    /// <summary>Gets or sets whether the checkbox is checked.</summary>
    public bool IsChecked {
        get => CheckBox.Elements(WordXml.W14, "checked").FirstOrDefault().Attr(WordXml.W14, "val") == "1";
        set {
            OfficeXmlNode box = CheckBox;
            if (!box.IsNone) {
                OfficeXmlNode check = box.Elements(WordXml.W14, "checked").FirstOrDefault();
                if (check.IsNone) check = WordParagraph.InsertBeforeTerminalExtension(box, box.CreateElement(WordXml.W14, "checked", "w14"));
                WordXmlNodes.SetAttribute(check, "w14", WordXml.W14, "val", value ? "1" : "0");
            }

            OfficeXmlNode content = WordStructuredDocumentTag.Child(Node, "sdtContent", create: true);
            OfficeXmlNode run = WordStructuredDocumentTag.Child(content, "r", create: true);
            OfficeXmlNode fonts = run.GetOrPrependChild(WordXml.W, "rPr").GetOrAddChild(WordXml.W, "rFonts", WRPrView.Order);
            fonts.SetAttribute(WordXml.W, "ascii", SymbolFont);
            fonts.SetAttribute(WordXml.W, "hAnsi", SymbolFont);
            fonts.SetAttribute(WordXml.W, "eastAsia", SymbolFont);
            fonts.SetAttribute(WordXml.W, "cs", SymbolFont);
            WordStructuredDocumentTag.WriteText(_document, Node, value ? CheckedSymbol : UncheckedSymbol);
        }
    }

    /// <summary>Gets the alias associated with this checkbox control.</summary>
    public string? Alias => WordStructuredDocumentTag.ReadAlias(Node);

    /// <summary>Gets or sets the tag value for this checkbox control.</summary>
    public string? Tag {
        get => WordStructuredDocumentTag.ReadTag(Node);
        set {
            if (!Node.WChild("sdtPr").IsNone) WordStructuredDocumentTag.WriteTag(_document, Node, value);
        }
    }

    /// <summary>Removes the checkbox from the paragraph.</summary>
    public void Remove() => WordStructuredDocumentTag.Remove(_document, Node);
}
