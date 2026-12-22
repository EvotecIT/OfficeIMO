using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word.OpenXml;

/// <summary>
/// Reads WordprocessingML through <see cref="OfficeXmlNode"/>, so the model and the converters share one
/// implementation of the format's reading rules.
/// </summary>
/// <remarks>
/// Enumerated values are read as the XML token the attribute holds (<c>"center"</c>, <c>"auto"</c>), exactly as the
/// schema spells it. On/off values follow the schema: a missing <c>w:val</c> is on. Names that read a
/// <c>w:</c> attribute start with <c>W</c> (<see cref="WVal"/>, <see cref="WAttr"/>), so they never meet the shared chart
/// readers' unqualified <c>Val()</c>; <c>FirstDescendant</c> and <c>Ancestor</c> with a namespace id come from the shared
/// <see cref="OfficeChartXml"/> helpers.
/// </remarks>
internal static class WordXml {
    internal const int W = OfficeXmlNamespaces.WordprocessingML;
    internal const int A = OfficeXmlNamespaces.DrawingML;

    /// <summary>The ordered child names of a schema element whose children all use one namespace.</summary>
    internal static OfficeXmlChildOrder ChildOrder(int namespaceId, params string[] names) {
        var namespaces = new int[names.Length];
        for (int index = 0; index < namespaces.Length; index++) namespaces[index] = namespaceId;
        return new OfficeXmlChildOrder(namespaces, names);
    }

    internal const int R = OfficeXmlNamespaces.Relationships;
    internal const int M = OfficeXmlNamespaces.Math;
    internal const int Wp = OfficeXmlNamespaces.WordprocessingDrawing;
    internal const int Pic = OfficeXmlNamespaces.Picture;
    internal const int C = OfficeXmlNamespaces.Chart;
    internal const int Dgm = OfficeXmlNamespaces.Diagram;
    internal const int Mc = OfficeXmlNamespaces.MarkupCompatibility;
    internal const int V = OfficeXmlNamespaces.Vml;
    internal const int O = OfficeXmlNamespaces.VmlOffice;
    internal const int Wvml = OfficeXmlNamespaces.VmlWord;
    internal const int Xml = OfficeXmlNamespaces.Xml;

    internal const string W14 = "http://schemas.microsoft.com/office/word/2010/wordml";
    internal const string W15 = "http://schemas.microsoft.com/office/word/2012/wordml";
    internal const string Wps = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
    internal const string Wpg = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup";
    internal const string Wpc = "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas";
    internal const string Wp14 = "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing";
    internal const string A14 = "http://schemas.microsoft.com/office/drawing/2010/main";

    /// <summary>Reads visible text from the XML in document order.</summary>
    internal static string VisibleText(this OfficeXmlNode element) => WordParagraph.ReadVisibleText(element);

    /// <summary>Reads visible text with a caller-selected separator for page and column breaks.</summary>
    internal static string VisibleText(this OfficeXmlNode element, char nonTextBreakReplacement) =>
        WordParagraph.ReadVisibleText(element, nonTextBreakReplacement);

    // ---- Navigation -----------------------------------------------------------------------------------------------

    /// <summary>The child elements, in document order.</summary>
    internal static IEnumerable<OfficeXmlNode> Elements(this OfficeXmlNode element) {
        for (OfficeXmlNode child = element.FirstChild; !child.IsNone; child = child.NextSibling) yield return child;
    }

    /// <summary>Immediate content, with matching compatibility branches flattened and extension lists skipped.</summary>
    internal static SelectedChildSequence SelectedChildren(this OfficeXmlNode element) => new(element);

    /// <summary>The children <see cref="SelectedChildren"/> reads, enumerated by <c>foreach</c> without an allocation.</summary>
    internal readonly struct SelectedChildSequence(OfficeXmlNode element) : IEnumerable<OfficeXmlNode> {
        private readonly OfficeXmlNode _element = element;

        public Enumerator GetEnumerator() => new(_element);
        IEnumerator<OfficeXmlNode> IEnumerable<OfficeXmlNode>.GetEnumerator() => GetEnumerator();
        System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator() => GetEnumerator();

        internal struct Enumerator(OfficeXmlNode element) : IEnumerator<OfficeXmlNode> {
            private bool _started;

            public OfficeXmlNode Current { get; private set; }
            readonly object System.Collections.IEnumerator.Current => Current;

            public bool MoveNext() {
                if (_started && Current.IsNone) return false;
                OfficeXmlNode child = _started ? Next(Current) : element.FirstChild;
                _started = true;
                while (!child.IsNone) {
                    if (child.Is(Mc, "AlternateContent")) {
                        OfficeXmlNode selected = WordAlternateContentResolver.SelectBranch(child).FirstChild;
                        if (!selected.IsNone) {
                            child = selected;
                            continue;
                        }
                    } else if (child.LocalName != "extLst") {
                        Current = child;
                        return true;
                    }
                    child = Next(child);
                }
                Current = default;
                return false;
            }

            private readonly OfficeXmlNode Next(OfficeXmlNode child) {
                while (child.NextSibling.IsNone && child.Parent != element) {
                    OfficeXmlNode branch = child.Parent;
                    if (branch.IsNone) return default;
                    child = branch.Parent;
                    if (child.IsNone) return default;
                }
                return child.NextSibling;
            }

            public readonly void Reset() => throw new NotSupportedException();
            public readonly void Dispose() { }
        }
    }

    /// <summary>The child elements with this name, in document order.</summary>
    internal static IEnumerable<OfficeXmlNode> Elements(this OfficeXmlNode element, int namespaceId, string localName) {
        for (OfficeXmlNode child = element.FirstChild; !child.IsNone; child = child.NextSibling) {
            if (child.Is(namespaceId, localName)) yield return child;
        }
    }

    /// <summary>The child elements with this name in a namespace outside the fixed ones.</summary>
    internal static IEnumerable<OfficeXmlNode> Elements(this OfficeXmlNode element, string namespaceUri, string localName) {
        for (OfficeXmlNode child = element.FirstChild; !child.IsNone; child = child.NextSibling) {
            if (child.Is(namespaceUri, localName)) yield return child;
        }
    }

    /// <summary>The <c>w:</c> child elements with this name.</summary>
    internal static IEnumerable<OfficeXmlNode> WElements(this OfficeXmlNode element, string localName) => element.Elements(W, localName);

    /// <summary>The first <c>w:</c> child with this name, or <see cref="OfficeXmlNode.None"/>.</summary>
    internal static OfficeXmlNode WChild(this OfficeXmlNode element, string localName) {
        if (element.IsNone) return default;
        if (LeadingPropertyContent(localName) is not { } content || !element.Is(W, PropertyOwner(localName))) return element.Child(W, localName);
        // The schema puts a property element before the content of its owner, so a table with many
        // rows or a paragraph with many runs is not scanned to the end when the properties are absent.
        for (OfficeXmlNode child = element.FirstChild; !child.IsNone; child = child.NextSibling) {
            if (child.Is(W, localName)) return child;
            if (child.Is(W, content)) return default;
        }
        return default;
    }

    private static string? LeadingPropertyContent(string localName) => localName switch {
        "tblPr" => "tr",
        "trPr" => "tc",
        "pPr" => "r",
        _ => null
    };

    private static string PropertyOwner(string localName) => localName switch {
        "tblPr" => "tbl",
        "trPr" => "tr",
        _ => "p"
    };

    /// <summary>The last child element with this name, or <see cref="OfficeXmlNode.None"/>.</summary>
    internal static OfficeXmlNode LastChild(this OfficeXmlNode element, int namespaceId, string localName) {
        for (OfficeXmlNode child = element.LastChild; !child.IsNone; child = child.PreviousSibling) {
            if (child.Is(namespaceId, localName)) return child;
        }
        return default;
    }

    /// <summary>Every element below this one, depth first in document order.</summary>
    internal static IEnumerable<OfficeXmlNode> DescendantElements(this OfficeXmlNode element) =>
        DescendantElements(element, excludeUnknownContent: false);

    /// <summary>Walks the elements in document order, optionally stopping at opaque story markup.</summary>
    internal static IEnumerable<OfficeXmlNode> DescendantElements(this OfficeXmlNode element, bool excludeUnknownContent) {
        if (element.IsNone) yield break;
        OfficeXmlNode node = element.FirstChild;
        while (!node.IsNone) {
            bool skip = excludeUnknownContent && (node.LocalName == "extLst" || !IsWordStoryMarkup(node));
            if (!skip) yield return node;
            OfficeXmlNode next = skip ? default : node.FirstChild;
            if (next.IsNone) {
                while (!node.IsNone && !node.Equals(element)) {
                    next = node.NextSibling;
                    if (!next.IsNone) break;
                    node = node.Parent;
                }
                if (node.IsNone || node.Equals(element)) yield break;
            }
            node = next;
        }
    }

    // With compatibility processing disabled, known content in both branches counts as story markup. Processed packages
    // reach this walk with only the selected content. An unknown wrapper keeps its descendants opaque in either case.
    internal static bool IsWordStoryMarkup(OfficeXmlNode node) {
        return node.NamespaceId is W or A or Wp or OfficeXmlNamespaces.Math or OfficeXmlNamespaces.Vml
            or OfficeXmlNamespaces.VmlOffice or OfficeXmlNamespaces.VmlWord or OfficeXmlNamespaces.DrawingCompatibility
            || node.NamespaceId == Mc && node.LocalName is "AlternateContent" or "Choice" or "Fallback"
            || node.NamespaceUri is Wps or Wpg or Wpc or W14 or W15 or A14;
    }

    /// <summary>The elements with this name below this one, depth first in document order, read lazily.</summary>
    internal static IEnumerable<OfficeXmlNode> DescendantElements(this OfficeXmlNode element, int namespaceId, string localName) {
        foreach (OfficeXmlNode node in element.DescendantElements()) {
            if (node.Is(namespaceId, localName)) yield return node;
        }
    }

    /// <summary>The elements with this name, in a namespace outside the fixed ones, below this one.</summary>
    internal static IEnumerable<OfficeXmlNode> DescendantElements(this OfficeXmlNode element, string namespaceUri, string localName) {
        foreach (OfficeXmlNode node in element.DescendantElements()) {
            if (node.Is(namespaceUri, localName)) yield return node;
        }
    }

    /// <summary>
    /// The first element with this name below this one, in document order, or <see cref="OfficeXmlNode.None"/>. It
    /// walks every element, both branches of <c>mc:AlternateContent</c> included, as for a document
    /// opened without markup compatibility processing. (The shared
    /// <c>OfficeChartXml.FirstDescendant</c> leaves alternate content out, which suits chart parts, not stories.)
    /// </summary>
    internal static OfficeXmlNode FirstDescendantElement(this OfficeXmlNode element, int namespaceId, string localName) {
        foreach (OfficeXmlNode node in element.DescendantElements()) {
            if (node.Is(namespaceId, localName)) return node;
        }
        return default;
    }

    /// <summary>The first element with this name, in a namespace outside the fixed ones, below this one.</summary>
    internal static OfficeXmlNode FirstDescendantElement(this OfficeXmlNode element, string namespaceUri, string localName) {
        foreach (OfficeXmlNode node in element.DescendantElements()) {
            if (node.Is(namespaceUri, localName)) return node;
        }
        return default;
    }

    /// <summary>Whether an element with this name is below this one, alternate content included.</summary>
    internal static bool HasDescendant(this OfficeXmlNode element, int namespaceId, string localName) =>
        !element.FirstDescendantElement(namespaceId, localName).IsNone;

    /// <summary>
    /// Every element below this one, depth first in document order, without entering extension lists
    /// (<c>extLst</c>). Extension lists carry producer metadata, such as filtered chart series or properties of a
    /// later Office version, that can repeat the very elements a reader looks for. Extension content is
    /// unknown markup, so lookups for content never match inside one; DrawingML and chart reads use this walk to stay
    /// on the content itself. Unlike the shared <c>OfficeXmlNode.ContentDescendants</c>, it keeps
    /// <c>mc:AlternateContent</c>: both branches are content, and Word stories hold their drawings there.
    /// </summary>
    internal static IEnumerable<OfficeXmlNode> DescendantsSkippingExtLst(this OfficeXmlNode element) {
        if (element.IsNone) yield break;
        OfficeXmlNode node = element.FirstChild;
        while (!node.IsNone) {
            bool extension = node.LocalName == "extLst";
            if (!extension) yield return node;
            OfficeXmlNode next = extension ? default : node.FirstChild;
            if (next.IsNone) {
                while (!node.IsNone && !node.Equals(element)) {
                    next = node.NextSibling;
                    if (!next.IsNone) break;
                    node = node.Parent;
                }
                if (node.IsNone || node.Equals(element)) yield break;
            }
            node = next;
        }
    }

    /// <summary>The elements with this name below this one, outside extension lists (see <see cref="DescendantsSkippingExtLst(OfficeXmlNode)"/>).</summary>
    internal static IEnumerable<OfficeXmlNode> DescendantsSkippingExtLst(this OfficeXmlNode element, int namespaceId, string localName) {
        foreach (OfficeXmlNode node in element.DescendantsSkippingExtLst()) {
            if (node.Is(namespaceId, localName)) yield return node;
        }
    }

    /// <summary>The elements with this name, in a namespace outside the fixed ones, below this one and outside extension lists.</summary>
    internal static IEnumerable<OfficeXmlNode> DescendantsSkippingExtLst(this OfficeXmlNode element, string namespaceUri, string localName) {
        foreach (OfficeXmlNode node in element.DescendantsSkippingExtLst()) {
            if (node.Is(namespaceUri, localName)) yield return node;
        }
    }

    /// <summary>The first element with this name below this one and outside extension lists, or <see cref="OfficeXmlNode.None"/>.</summary>
    internal static OfficeXmlNode FirstDescendantSkippingExtLst(this OfficeXmlNode element, int namespaceId, string localName) {
        foreach (OfficeXmlNode node in element.DescendantsSkippingExtLst()) {
            if (node.Is(namespaceId, localName)) return node;
        }
        return default;
    }

    /// <summary>The first element with this name, in a namespace outside the fixed ones, below this one and outside extension lists.</summary>
    internal static OfficeXmlNode FirstDescendantSkippingExtLst(this OfficeXmlNode element, string namespaceUri, string localName) {
        foreach (OfficeXmlNode node in element.DescendantsSkippingExtLst()) {
            if (node.Is(namespaceUri, localName)) return node;
        }
        return default;
    }

    /// <summary>Whether an element with this name is below this one, outside extension lists.</summary>
    internal static bool HasDescendantSkippingExtLst(this OfficeXmlNode element, int namespaceId, string localName) =>
        !element.FirstDescendantSkippingExtLst(namespaceId, localName).IsNone;

    /// <summary>The ancestors, nearest first, without the element itself.</summary>
    internal static IEnumerable<OfficeXmlNode> Ancestors(this OfficeXmlNode element) {
        for (OfficeXmlNode node = element.IsNone ? default : element.Parent; !node.IsNone; node = node.Parent) yield return node;
    }

    /// <summary>The following sibling elements, nearest first.</summary>
    internal static IEnumerable<OfficeXmlNode> ElementsAfter(this OfficeXmlNode element) {
        for (OfficeXmlNode node = element.IsNone ? default : element.NextSibling; !node.IsNone; node = node.NextSibling) yield return node;
    }

    /// <summary>The preceding sibling elements, nearest first.</summary>
    internal static IEnumerable<OfficeXmlNode> ElementsBefore(this OfficeXmlNode element) {
        for (OfficeXmlNode node = element.IsNone ? default : element.PreviousSibling; !node.IsNone; node = node.PreviousSibling) yield return node;
    }

    /// <summary>Whether the element is a <c>w:</c> element with this name.</summary>
    internal static bool IsW(this OfficeXmlNode element, string localName) => !element.IsNone && element.Is(W, localName);

    /// <summary>Whether the element has child elements.</summary>
    internal static bool HasChildren(this OfficeXmlNode element) => !element.IsNone && !element.FirstChild.IsNone;

    // ---- Classification -------------------------------------------------------------------------------------------

    /// <summary>
    /// The level of a <c>w:sdt</c> by where it sits (run, block, row or cell): content controls, custom XML and
    /// markup-compatibility branches pass their own context on to their content. <see cref="WordContentControlLevel.None"/>
    /// where its position gives it no level.
    /// </summary>
    internal static WordContentControlLevel ContentControlLevel(this OfficeXmlNode sdt) {
        if (!sdt.IsW("sdt")) return WordContentControlLevel.None;
        OfficeXmlNode parent = sdt.Parent;
        while (true) {
            while (parent.Is(Mc, "Choice") || parent.Is(Mc, "Fallback") || parent.Is(Mc, "AlternateContent")) parent = parent.Parent;
            if (parent.IsW("sdtContent")) return parent.Parent.ContentControlLevel();
            if (!parent.IsW("customXml")) break;
            parent = parent.Parent;
        }
        if (parent.IsNone) return WordContentControlLevel.None;
        if (parent.NamespaceId == M) {
            switch (parent.LocalName) {
                case "oMath": case "e": case "num": case "den": case "sub": case "sup": case "deg": case "lim": case "fName":
                    return WordContentControlLevel.Run;
                default:
                    return WordContentControlLevel.None;
            }
        }
        if (parent.NamespaceId != W) return WordContentControlLevel.None;
        switch (parent.LocalName) {
            case "p": case "hyperlink": case "fldSimple": case "dir": case "bdo":
            case "ins": case "del": case "moveFrom": case "moveTo":
                return WordContentControlLevel.Run;
            case "body": case "txbxContent": case "tc": case "hdr": case "ftr": case "footnote": case "endnote":
            case "comment": case "docPartBody":
                return WordContentControlLevel.Block;
            case "tr":
                return WordContentControlLevel.Cell;
            case "tbl":
                return WordContentControlLevel.Row;
            default:
                return WordContentControlLevel.None;
        }
    }

    /// <summary>Whether the element is an inline <c>w:sdt</c>, a run-level content control.</summary>
    internal static bool IsRunContentControl(this OfficeXmlNode element) => element.ContentControlLevel() == WordContentControlLevel.Run;

    /// <summary>
    /// Whether the element is a tracked change that holds content (<c>w:ins</c>, <c>w:del</c>, <c>w:moveFrom</c> or
    /// <c>w:moveTo</c> around content), not the same-named revision mark inside run, row,
    /// numbering or math-control properties.
    /// </summary>
    internal static bool IsTrackedChangeContainer(this OfficeXmlNode element) {
        if (element.IsNone || element.NamespaceId != W) return false;
        switch (element.LocalName) {
            case "ins": case "del": case "moveFrom": case "moveTo":
                OfficeXmlNode parent = element.Parent;
                return !(parent.IsW("rPr") || parent.IsW("trPr") || parent.IsW("numPr") || parent.IsW("smartTag") ||
                    parent.Is(M, "ctrlPr"));
            default:
                return false;
        }
    }

    // ---- Values ---------------------------------------------------------------------------------------------------

    /// <summary>A <c>w:</c> attribute, or null when the element or the attribute is missing.</summary>
    internal static string? WAttr(this OfficeXmlNode element, string localName) =>
        element.IsNone ? null : element.Attribute(W, localName);

    /// <summary>The element's <c>w:val</c>, or null when the element or the value is missing.</summary>
    internal static string? WVal(this OfficeXmlNode element) => element.IsNone ? null : element.Attribute(W, "val");

    /// <summary>The <c>w:val</c> of the first <c>w:</c> child with this name.</summary>
    internal static string? ChildVal(this OfficeXmlNode element, string localName) => element.WChild(localName).WVal();

    /// <summary>An attribute with no namespace, or null.</summary>
    internal static string? Attr(this OfficeXmlNode element, string localName) =>
        element.IsNone ? null : element.Attribute(OfficeXmlNamespaces.None, localName);

    /// <summary>An attribute in a namespace outside the fixed ones, or null.</summary>
    internal static string? Attr(this OfficeXmlNode element, string namespaceUri, string localName) {
        if (element.IsNone) return null;
        if (OfficeXmlNamespaces.TryGetKnownId(namespaceUri, out int id)) return element.Attribute(id, localName);
        foreach (OfficeXmlAttribute attribute in element.Attributes()) {
            if (attribute.LocalName == localName && attribute.NamespaceUri == namespaceUri) return attribute.Value;
        }
        return null;
    }

    /// <summary>
    /// Whether an on/off element is on: present without <c>w:val</c>, or with a true value. A missing element is off;
    /// a value that isn't a valid on/off token throws <see cref="FormatException"/>.
    /// </summary>
    internal static bool IsOn(this OfficeXmlNode element) => WordXmlEdits.ReadOnOff(element);

    internal static OfficeXmlNode CloneInlineShell(OfficeXmlNode node, OfficeXmlNode retainedChild = default) {
        OfficeXmlNode shell = node.Clone();
        foreach (OfficeXmlNode child in shell.Elements().ToArray()) child.Remove();
        if (retainedChild.Exists) shell.Append(retainedChild.Clone(preserveMarkup: true));
        return shell;
    }

    internal static bool HasInlineAnnotations(OfficeXmlNode node) => node.Tree is { } tree && tree.HasFragmentAnnotations(node.Node);

    /// <summary>An on/off element's state: null when it is missing, otherwise as <see cref="IsOn"/>.</summary>
    internal static bool? OnOff(this OfficeXmlNode element) => element.IsNone ? null : WordXmlEdits.ReadOnOff(element);

    /// <summary>
    /// An on/off attribute value: true, false, or null when missing. A value that isn't a valid on/off token throws
    /// <see cref="FormatException"/>.
    /// </summary>
    internal static bool? ParseOnOff(string? value) => OfficeXmlViewValues.ParseOnOffStrict(value);

    /// <summary>An on/off attribute, or null when it or the element is missing.</summary>
    internal static bool? OnOffAttr(this OfficeXmlNode element, int namespaceId, string localName) =>
        element.IsNone ? null : ParseOnOff(element.Attribute(namespaceId, localName));

    /// <summary>A <c>xsd:boolean</c> attribute, or null when missing or not a boolean.</summary>
    internal static bool? ParseBoolean(string? value) => OfficeXmlViewValues.ParseBoolean(value);

    /// <summary>An integer, or null when missing or not an integer.</summary>
    internal static int? ParseInt32(string? value) => OfficeXmlViewValues.ParseInt32(value);

    /// <summary>A short integer, or null when missing, not an integer or out of range.</summary>
    internal static short? ParseInt16(string? value) => OfficeXmlViewValues.ParseInt16(value);

    /// <summary>An unsigned integer, or null when missing or not one.</summary>
    internal static uint? ParseUInt32(string? value) => OfficeXmlViewValues.ParseUInt32(value);

    /// <summary>A long integer, or null when missing or not one.</summary>
    internal static long? ParseInt64(string? value) => OfficeXmlViewValues.ParseInt64(value);

    /// <summary>An <c>xsd:double</c>, or null when missing or not a number.</summary>
    internal static double? ParseDouble(string? value) => OfficeXmlViewValues.ParseDouble(value);

    /// <summary>A <c>w:</c> integer attribute, or null.</summary>
    internal static int? WInt32(this OfficeXmlNode element, string localName) => ParseInt32(element.WAttr(localName));

    /// <summary>A <c>w:</c> unsigned integer attribute, or null.</summary>
    internal static uint? WUInt32(this OfficeXmlNode element, string localName) => ParseUInt32(element.WAttr(localName));

    /// <summary>An unqualified integer attribute, or null.</summary>
    internal static int? Int32Attr(this OfficeXmlNode element, string localName) => ParseInt32(element.Attr(localName));

    /// <summary>An unqualified long integer attribute, or null.</summary>
    internal static long? Int64Attr(this OfficeXmlNode element, string localName) => ParseInt64(element.Attr(localName));

    /// <summary>The element's text and its descendants'.</summary>
    internal static string Text(this OfficeXmlNode element) => element.IsNone ? string.Empty : element.InnerText;

    // ---- Schema orders the converters build in --------------------------------------------------------------------

    /// <summary>The children of <c>w:style</c> in schema order.</summary>
    internal static readonly OfficeXmlChildOrder StyleOrder = WStyleView.Order;

    /// <summary>The children of a numbering level (<c>w:lvl</c>) in schema order.</summary>
    internal static readonly OfficeXmlChildOrder LevelOrder = WLvlView.Order;

    /// <summary>The children of <c>w:tblPr</c> in schema order.</summary>
    internal static readonly OfficeXmlChildOrder TablePropertiesOrder = WTblPrView.Order;

    /// <summary>
    /// The children of <c>w:tblCellMar</c> and <c>w:tcMar</c> in schema order: <c>start</c> before <c>left</c> and
    /// <c>end</c> before <c>right</c>.
    /// </summary>
    internal static readonly OfficeXmlChildOrder TableCellMarginsOrder = WTblCellMarView.Order;

    /// <summary>The children of <c>w:tcPr</c> in schema order.</summary>
    internal static readonly OfficeXmlChildOrder TableCellPropertiesOrder = WTcPrView.Order;
}

/// <summary>The level of a <c>w:sdt</c> content control, as <see cref="WordXml.ContentControlLevel"/> reads it.</summary>
internal enum WordContentControlLevel {
    /// <summary>Not a content control with a level by position.</summary>
    None,
    /// <summary>An inline control in paragraph content (<c>SdtRun</c>).</summary>
    Run,
    /// <summary>A block-level control (<c>SdtBlock</c>).</summary>
    Block,
    /// <summary>A control holding table rows (<c>SdtRow</c>).</summary>
    Row,
    /// <summary>A control holding table cells (<c>SdtCell</c>).</summary>
    Cell
}
