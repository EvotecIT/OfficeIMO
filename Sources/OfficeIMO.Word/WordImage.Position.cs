using System.Globalization;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

public partial class WordImage {
    /// <summary>Gets or sets the horizontal reference used by a floating image.</summary>
    public WordHorizontalRelativePosition HorizontalPositionRelativeFrom {
        get {
            string? token = PositionNode(horizontal: true, required: true).Attribute("relativeFrom");
            return token == null ? WordHorizontalRelativePosition.Page : WordDrawingPosition.Parse<WordHorizontalRelativePosition>(token);
        }
        set {
            PositionNode(horizontal: true, required: true).SetAttribute("relativeFrom", WordDrawingPosition.Token(value));
            MarkImageChanged();
        }
    }

    /// <summary>Gets or sets the horizontal image offset. Inline images have no page offset and return null.</summary>
    public OfficeLength? HorizontalPositionOffset {
        get => ReadPositionOffset(PositionNode(horizontal: true, required: false).Child(WordXml.Wp, "posOffset"));
        set => WritePositionOffset(horizontal: true, value);
    }

    /// <summary>Gets or sets the vertical reference used by a floating image.</summary>
    public WordVerticalRelativePosition VerticalPositionRelativeFrom {
        get {
            string? token = PositionNode(horizontal: false, required: true).Attribute("relativeFrom");
            return token == null ? WordVerticalRelativePosition.Page : WordDrawingPosition.Parse<WordVerticalRelativePosition>(token);
        }
        set {
            PositionNode(horizontal: false, required: true).SetAttribute("relativeFrom", WordDrawingPosition.Token(value));
            MarkImageChanged();
        }
    }

    /// <summary>Gets or sets the vertical image offset. Inline images have no page offset and return null.</summary>
    public OfficeLength? VerticalPositionOffset {
        get => ReadPositionOffset(PositionNode(horizontal: false, required: false).Child(WordXml.Wp, "posOffset"));
        set => WritePositionOffset(horizontal: false, value);
    }

    internal OfficeXmlNode PositionNode(bool horizontal, bool required) {
        OfficeXmlNode anchor = ImageDrawingNode.Child(WordXml.Wp, "anchor");
        OfficeXmlNode position = anchor.Child(WordXml.Wp, horizontal ? "positionH" : "positionV");
        if (!required || !position.IsNone) return position;
        string axis = horizontal ? "Horizontal" : "Vertical";
        if (!ImageDrawingNode.Child(WordXml.Wp, "inline").IsNone)
            throw new InvalidOperationException($"Inline images do not have {axis}Position property.");
        if (anchor.IsNone) throw new InvalidOperationException("Anchor is missing.");
        throw new InvalidOperationException($"{axis}Position is missing.");
    }

    private static OfficeLength? ReadPositionOffset(OfficeXmlNode offset) =>
        long.TryParse(offset.InnerText, NumberStyles.Integer, CultureInfo.InvariantCulture, out long value)
            ? OfficeLength.Emus(value) : null;

    private void WritePositionOffset(bool horizontal, OfficeLength? value) {
        OfficeXmlNode position = PositionNode(horizontal, required: true);
        OfficeXmlNode existing = position.Child(WordXml.Wp, "posOffset");
        if (value.HasValue) {
            position.RemoveChildren(WordXml.Wp, "align");
            OfficeXmlNode replacement = position.CreateElement(WordXml.Wp, "posOffset");
            replacement.SetInnerText(value.Value.ToEmus().ToString(CultureInfo.InvariantCulture));
            if (existing.IsNone) WordParagraph.InsertBeforeTerminalExtension(position, replacement);
            else position.InsertBefore(replacement, existing);
        }
        if (!existing.IsNone) existing.Remove();
        MarkImageChanged();
    }
}
