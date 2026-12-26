namespace OfficeIMO.OpenDocument;

/// <summary>Counter shown in an ordered list label.</summary>
public enum OdtNumberFormat {
    /// <summary>1, 2, 3.</summary>
    Decimal,
    /// <summary>A, B, C.</summary>
    UpperLetter,
    /// <summary>a, b, c.</summary>
    LowerLetter,
    /// <summary>I, II, III.</summary>
    UpperRoman,
    /// <summary>i, ii, iii.</summary>
    LowerRoman
}

/// <summary>Separator between a list label and its paragraph.</summary>
public enum OdtLabelSpacing {
    /// <summary>Advance to the list tab stop.</summary>
    Tab,
    /// <summary>Insert a space.</summary>
    Space,
    /// <summary>Start the paragraph immediately after the label.</summary>
    Nothing
}

public sealed partial class OdtList {
    private static readonly XNamespace Text = OdfNamespaces.Text;
    private static readonly XNamespace Style = OdfNamespaces.Style;
    internal static IEnumerable<XElement> ContainingLists(XElement element) => element.AncestorsAndSelf()
        .TakeWhile(parent => parent.Name != OdfNamespaces.Table + "table-cell")
        .Where(parent => parent.Name == Text + "list");
    private int Depth => ContainingLists(_element).Count();
    internal string? StyleName => ContainingLists(_element)
        .Attributes(Text + "style-name").FirstOrDefault()?.Value;
    internal XElement? Level => OdfListStyleStore.FindLevel(
        OdfListStyleStore.Resolve(_document, StyleName, _document.GetPartPath(_element)), Depth);

    /// <summary>Counter format, or null for bullets and unsupported numbering systems.</summary>
    public OdtNumberFormat? NumberFormat => (string?)Level?.Attribute(Style + "num-format") switch {
        "1" => OdtNumberFormat.Decimal, "A" => OdtNumberFormat.UpperLetter, "a" => OdtNumberFormat.LowerLetter,
        "I" => OdtNumberFormat.UpperRoman, "i" => OdtNumberFormat.LowerRoman, _ => null
    };

    /// <summary>Literal text before the counter.</summary>
    public string Prefix => (string?)Level?.Attribute(Style + "num-prefix") ?? string.Empty;

    /// <summary>Literal text after the counter.</summary>
    public string Suffix => (string?)Level?.Attribute(Style + "num-suffix") ?? string.Empty;

    /// <summary>Label separator, or null for legacy width-based positioning or unknown separators.</summary>
    public OdtLabelSpacing? LabelSpacing => (string?)Level?.Element(Style + "list-level-properties")?
        .Element(Style + "list-level-label-alignment")?.Attribute(Text + "label-followed-by") switch {
        "listtab" => OdtLabelSpacing.Tab, "space" => OdtLabelSpacing.Space, "nothing" => OdtLabelSpacing.Nothing, _ => null
    };

    /// <summary>Defines this list's numbered level without changing other lists that share its style.</summary>
    public OdtList Numbering(OdtNumberFormat format, string prefix = "", string suffix = ".", OdtLabelSpacing spacing = OdtLabelSpacing.Tab) {
        string token = format switch {
            OdtNumberFormat.Decimal => "1", OdtNumberFormat.UpperLetter => "A", OdtNumberFormat.LowerLetter => "a",
            OdtNumberFormat.UpperRoman => "I", OdtNumberFormat.LowerRoman => "i",
            _ => throw new ArgumentOutOfRangeException(nameof(format))
        };
        string separator = spacing switch {
            OdtLabelSpacing.Tab => "listtab", OdtLabelSpacing.Space => "space", OdtLabelSpacing.Nothing => "nothing",
            _ => throw new ArgumentOutOfRangeException(nameof(spacing))
        };
        int depth = Depth;
        string part = _document.GetPartPath(_element);
        var original = OdfListStyleStore.Resolve(_document, StyleName, part);
        string name = OdfListStyleStore.Create(_document, true, part, depth);
        var style = OdfListStyleStore.Resolve(_document, name, part)!;
        var level = style.Elements().Single();
        if (original != null) {
            var replaced = OdfListStyleStore.FindLevel(original, depth, exact: true);
            style.Add(original.Elements().Where(child => child != replaced));
        }
        level.SetAttributeValue(Style + "num-format", token);
        level.SetAttributeValue(Style + "num-prefix", prefix);
        level.SetAttributeValue(Style + "num-suffix", suffix);
        string indent = (depth * 18).ToString(CultureInfo.InvariantCulture) + "pt";
        level.ReplaceNodes(new XElement(Style + "list-level-properties",
            new XAttribute(Text + "list-level-position-and-space-mode", "label-alignment"),
            new XElement(Style + "list-level-label-alignment",
                new XAttribute(Text + "label-followed-by", separator),
                spacing == OdtLabelSpacing.Tab ? new XAttribute(Text + "list-tab-stop-position", indent) : null,
                new XAttribute(OdfNamespaces.Fo + "margin-left", indent),
                new XAttribute(OdfNamespaces.Fo + "text-indent", "-18pt"))));
        _element.SetAttributeValue(Text + "style-name", name);
        _document.MarkPartDirty(part);
        return this;
    }

    /// <summary>Counts this list's items without showing a label, which an empty number format stands for.</summary>
    internal OdtList HiddenNumbering(OdtLabelSpacing spacing, string prefix = "") {
        Numbering(OdtNumberFormat.Decimal, prefix, suffix: string.Empty, spacing: spacing);
        Level!.SetAttributeValue(Style + "num-format", string.Empty);
        return this;
    }

    /// <summary>Places the label and text of this list's level, in points, and sets the character of a bullet.</summary>
    internal void SetLevelLayout(double left, double firstLine, string? bullet) {
        XElement? level = Level;
        if (level == null) return;
        if (bullet != null) level.SetAttributeValue(Text + "bullet-char", bullet);
        XElement? alignment = level.Descendants(Style + "list-level-label-alignment").FirstOrDefault();
        if (alignment == null) {
            alignment = new XElement(Style + "list-level-label-alignment", new XAttribute(Text + "label-followed-by", "listtab"));
            level.ReplaceNodes(new XElement(Style + "list-level-properties",
                new XAttribute(Text + "list-level-position-and-space-mode", "label-alignment"), alignment));
        }
        string indent = OdfLength.Format(OfficeLength.Points(left))!;
        if ((string?)alignment.Attribute(Text + "label-followed-by") == "listtab") alignment.SetAttributeValue(Text + "list-tab-stop-position", indent);
        alignment.SetAttributeValue(OdfNamespaces.Fo + "margin-left", indent);
        alignment.SetAttributeValue(OdfNamespaces.Fo + "text-indent", OdfLength.Format(OfficeLength.Points(firstLine)));
        _document.MarkPartDirty(_document.GetPartPath(_element));
    }

    /// <summary>Identifier of the preceding list explicitly continued by this list.</summary>
    public string? ContinuedListId => (string?)_element.Attribute(Text + "continue-list");

    /// <summary>Whether the list requests continuation of the previous counter of its style.</summary>
    public bool ContinueNumbering => (string?)_element.Attribute(Text + "continue-numbering") is "true" or "1";

    /// <summary>Resumes the numbering and style of an earlier list at the same depth. Pass null to stop continuing it.</summary>
    public void ContinueFrom(OdtList? previous) {
        string? id = null;
        if (previous != null) {
            if (_element.Document != previous._element.Document || Depth != previous.Depth ||
                XNode.DocumentOrderComparer.Compare(previous._element, _element) >= 0 ||
                previous.NumberFormat == null) {
                throw new ArgumentException("Expected an earlier numbered list at the same depth in this part.", nameof(previous));
            }
            id = (string?)previous._element.Attribute(XNamespace.Xml + "id") ?? "list" + Guid.NewGuid().ToString("N");
            previous._element.SetAttributeValue(XNamespace.Xml + "id", id);
            _element.SetAttributeValue(Text + "style-name", previous.StyleName);
        }
        _element.SetAttributeValue(Text + "continue-list", id);
        _element.SetAttributeValue(Text + "continue-numbering", null);
        _document.MarkPartDirty(_document.GetPartPath(_element));
    }
}
