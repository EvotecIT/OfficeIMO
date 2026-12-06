using System.Globalization;
using System.Xml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

/// <summary>Represents a date picker content control within a paragraph.</summary>
[PowerForge.Fluent.Fluent, PowerForge.Fluent.FluentScope]
public sealed class WordDatePicker : WordElement {
    private readonly WordDocument _document;
    private readonly OfficeXmlNode _node;
    internal OfficeXmlNode Node => _document.ReadRetainedNode(_node);

    internal WordDatePicker(WordDocument document, OfficeXmlNode control) {
        _document = document;
        _node = _document.TrackRetainedNode(control);
    }

    /// <summary>Gets the native text stored inside the control.</summary>
    public string? Text => WordStructuredDocumentTag.ReadText(Node);

    /// <summary>Gets or sets the selected date.</summary>
    public DateTime? Date {
        get {
            string? value = Node.WChild("sdtPr").WChild("date").WAttr("fullDate");
            return value == null ? null : XmlConvert.ToDateTime(value, XmlDateTimeSerializationMode.RoundtripKind);
        }
        set {
            OfficeXmlNode properties = Node.GetOrPrependChild(WordXml.W, "sdtPr");
            OfficeXmlNode date = WordStructuredDocumentTag.Child(properties, "date", create: true);
            date.SetAttribute(WordXml.W, "fullDate", value.HasValue
                ? XmlConvert.ToString(value.Value, XmlDateTimeSerializationMode.RoundtripKind) : null);
            WordStructuredDocumentTag.WriteText(_document, Node,
                value.HasValue ? value.Value.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) : string.Empty);
        }
    }

    /// <summary>Gets the alias associated with this date picker control.</summary>
    public string? Alias => WordStructuredDocumentTag.ReadAlias(Node);

    /// <summary>Gets or sets the tag value for this date picker control.</summary>
    public string? Tag {
        get => WordStructuredDocumentTag.ReadTag(Node);
        set => WordStructuredDocumentTag.WriteTag(_document, Node, value);
    }

    /// <summary>Removes the date picker from the paragraph.</summary>
    public void Remove() => WordStructuredDocumentTag.Remove(_document, Node);
}
