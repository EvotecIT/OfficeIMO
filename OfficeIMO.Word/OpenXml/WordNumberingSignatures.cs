using System.Globalization;
using System.Runtime.CompilerServices;
using System.Xml;
using System.Xml.Linq;

namespace OfficeIMO.Word.OpenXml;

/// <summary>
/// The numbering definition text the document comparer carries in reports and similarity scores. The text is the
/// markup of the <c>w:num</c> and <c>w:abstractNum</c> a list item uses, with generated identifiers cleared, spelled
/// the way it has always been spelled: each prefix declared after the attributes of the first element that uses it,
/// empty elements closed with <c> /&gt;</c>, and the attributes of known elements in their schema order (see
/// <see cref="NumberingKinds"/>).
/// </summary>
internal static partial class WordNumberingSignatures {
    private static readonly ConditionalWeakTable<WordPartView, StrongBox<XElement?>> NumberingMarkupByPart = new();
    private static readonly XNamespace NumberingNamespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly XName NumberingRootName = NumberingNamespace + "numbering";
    private static readonly XName NumName = NumberingNamespace + "num";
    private static readonly XName NumIdName = NumberingNamespace + "numId";
    private static readonly XName AbstractNumName = NumberingNamespace + "abstractNum";
    private static readonly XName AbstractNumIdName = NumberingNamespace + "abstractNumId";
    private static readonly XName ValName = NumberingNamespace + "val";
    private static readonly XName LevelName = NumberingNamespace + "lvl";
    private static readonly XName LevelOverrideName = NumberingNamespace + "lvlOverride";
    private static readonly XName LevelIndexName = NumberingNamespace + "ilvl";
    private static readonly XName TemplateCodeName = NumberingNamespace + "tplc";
    private static readonly XName NsidName = NumberingNamespace + "nsid";
    private static readonly XName TemplateName = NumberingNamespace + "tmpl";

    /// <summary>A date and time as a <c>w:date</c> value is written.</summary>
    internal static string FormatDateTime(DateTime value) => XmlConvert.ToString(value, XmlDateTimeSerializationMode.RoundtripKind);

    /// <summary>
    /// The numbering definition text of a list item as reports carry it: copies of its <c>w:num</c> and <c>w:abstractNum</c>
    /// with volatile and, unless they are compared, generated identifiers cleared, then the level and level override in
    /// use.
    /// </summary>
    internal static string ListNumberingSignature(WordPartView? numberingPart, string numberId, string level, bool compareGeneratedIds) {
        if (WordPackageView.TrySdkListNumberingSignature(numberingPart, numberId, level, compareGeneratedIds, out string sdkText)) return sdkText;

        XElement? numbering = GetNumberingMarkup(numberingPart);
        if (numbering == null || string.IsNullOrWhiteSpace(numberId)) {
            return string.Empty;
        }

        XElement? instance = numbering.Elements(NumName)
            .FirstOrDefault(item => string.Equals(IntegerText(item.Attribute(NumIdName)), numberId, StringComparison.Ordinal));
        if (instance == null) {
            return string.Empty;
        }

        int? abstractNumberId = ParseInteger(instance.Element(AbstractNumIdName)?.Attribute(ValName));
        XElement? abstractNum = abstractNumberId.HasValue
            ? numbering.Elements(AbstractNumName).FirstOrDefault(item => ParseInteger(item.Attribute(AbstractNumIdName)) == abstractNumberId.Value)
            : null;

        var instanceClone = new XElement(instance);
        XElement? abstractClone = abstractNum == null ? null : new XElement(abstractNum);
        if (abstractClone != null) {
            abstractClone.Elements(NsidName).Remove();
            abstractClone.Elements(TemplateName).Remove();
            foreach (XElement item in abstractClone.Descendants(LevelName)) {
                item.Attribute(TemplateCodeName)?.Remove();
            }
        }

        if (!compareGeneratedIds) {
            instanceClone.SetAttributeValue(NumIdName, "0");
            instanceClone.Element(AbstractNumIdName)?.SetAttributeValue(ValName, "0");
            abstractClone?.SetAttributeValue(AbstractNumIdName, "0");
        }

        XElement? resolvedLevel = abstractClone?.Elements(LevelName)
            .FirstOrDefault(item => string.Equals(IntegerText(item.Attribute(LevelIndexName)), level, StringComparison.Ordinal));
        XElement? resolvedOverride = instanceClone.Elements(LevelOverrideName)
            .FirstOrDefault(item => string.Equals(IntegerText(item.Attribute(LevelIndexName)), level, StringComparison.Ordinal));

        return string.Join(
            "|",
            NumberingOuterXml(instanceClone, numbering, NumKind),
            abstractClone == null ? string.Empty : NumberingOuterXml(abstractClone, numbering, AbstractNumKind),
            resolvedLevel == null ? string.Empty : NumberingOuterXml(resolvedLevel, numbering, LevelKind),
            resolvedOverride == null ? string.Empty : NumberingOuterXml(resolvedOverride, numbering, LevelOverrideKind));
    }

    /// <summary>
    /// The numbering definition a paragraph's numbering refers to, as paragraph match text carries it: the
    /// <c>w:abstractNum</c> and <c>w:num</c> with their identifiers cleared, or the identifier that could not be
    /// resolved. Similarity scores read this text, so it is kept as it was.
    /// </summary>
    internal static string NumberingDefinitionSignature(WordPartView? numberingPart, int numberingId, string level) {
        if (WordPackageView.TrySdkNumberingDefinitionSignature(numberingPart, numberingId, level, out string sdkText)) return sdkText;

        XElement? numbering = GetNumberingMarkup(numberingPart);
        if (numbering == null) {
            return numberingId.ToString(CultureInfo.InvariantCulture);
        }

        XElement? instance = numbering.Elements(NumName).FirstOrDefault(item => ParseInteger(item.Attribute(NumIdName)) == numberingId);
        if (instance == null) {
            return numberingId.ToString(CultureInfo.InvariantCulture);
        }

        int? abstractNumberId = ParseInteger(instance.Element(AbstractNumIdName)?.Attribute(ValName));
        if (abstractNumberId == null) {
            return numberingId.ToString(CultureInfo.InvariantCulture);
        }

        XElement? abstractNum = numbering.Elements(AbstractNumName)
            .FirstOrDefault(item => ParseInteger(item.Attribute(AbstractNumIdName)) == abstractNumberId.Value);
        if (abstractNum == null) {
            return abstractNumberId.Value.ToString(CultureInfo.InvariantCulture);
        }

        var clonedAbstract = new XElement(abstractNum);
        clonedAbstract.SetAttributeValue(AbstractNumIdName, "0");
        var clonedInstance = new XElement(instance);
        clonedInstance.SetAttributeValue(NumIdName, "0");
        clonedInstance.Element(AbstractNumIdName)?.SetAttributeValue(ValName, "0");

        return NumberingOuterXml(clonedAbstract, numbering, AbstractNumKind) + "|instance:" + NumberingOuterXml(clonedInstance, numbering, NumKind) + "|level:" + level;
    }

    private static XElement? GetNumberingMarkup(WordPartView? numberingPart) =>
        numberingPart == null ? null : NumberingMarkupByPart.GetValue(numberingPart, ReadNumberingMarkup).Value;

    // The numbering part's content as written, without the whitespace between elements.
    private static StrongBox<XElement?> ReadNumberingMarkup(WordPartView part) {
        using Stream content = part.OpenRead();
        using XmlReader reader = XmlReader.Create(content, new XmlReaderSettings {
            DtdProcessing = DtdProcessing.Prohibit,
            XmlResolver = null,
            IgnoreWhitespace = true
        });
        XElement? root = XDocument.Load(reader).Root;
        return new StrongBox<XElement?>(root?.Name == NumberingRootName ? root : null);
    }

    private static int? ParseInteger(XAttribute? attribute) =>
        attribute != null && int.TryParse(attribute.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int value) ? value : null;

    private static string? IntegerText(XAttribute? attribute) => ParseInteger(attribute)?.ToString(CultureInfo.InvariantCulture);

    // A copy of a child of the numbering root, or an element inside one, written with the prefixes in scope where it was read.
    private static string NumberingOuterXml(XElement element, XElement scope, int kind) {
        using var text = new StringWriter(CultureInfo.InvariantCulture);
        using (var writer = new XmlTextWriter(text)) {
            WriteNumberingElement(writer, element, scope, kind);
        }
        return text.ToString();
    }

    // An element of a known kind is written with its own prefix and its known attributes first, in the kind's order,
    // then the other attributes as the part lists them and the markup compatibility attributes last. An element of no known
    // kind keeps its prefix and attribute order, and so does everything inside it.
    private static void WriteNumberingElement(XmlTextWriter writer, XElement element, XElement scope, int kind) {
        XNamespace elementNamespace = element.Name.Namespace;
        bool alternateContent = kind != UnknownKind && elementNamespace == MarkupCompatibilityNamespace;
        string elementPrefix = kind == UnknownKind || alternateContent ? PrefixOf(element, elementNamespace, scope)
            : NumberingKinds[kind].Prefix;
        writer.WriteStartElement(elementPrefix, element.Name.LocalName, elementNamespace.NamespaceName);
        foreach (XAttribute attribute in element.Attributes()) {
            if (!attribute.IsNamespaceDeclaration) continue;
            if (attribute.Name.Namespace == XNamespace.None) writer.WriteAttributeString("xmlns", string.Empty, attribute.Value);
            else writer.WriteAttributeString("xmlns", attribute.Name.LocalName, XNamespace.Xmlns.NamespaceName, attribute.Value);
        }
        if (kind == UnknownKind || alternateContent) {
            foreach (XAttribute attribute in element.Attributes()) {
                if (!attribute.IsNamespaceDeclaration) WriteNumberingAttribute(writer, element, attribute, scope);
            }
        } else {
            NumberingKind known = NumberingKinds[kind];
            foreach (string name in known.Attributes) {
                XAttribute? attribute = element.Attribute(known.AttributeName(name));
                if (attribute != null) writer.WriteAttributeString(known.AttributePrefix(name), attribute.Name.LocalName, attribute.Name.NamespaceName, attribute.Value);
            }
            foreach (XAttribute attribute in element.Attributes()) {
                if (!attribute.IsNamespaceDeclaration && attribute.Name.Namespace != MarkupCompatibilityNamespace && !known.Knows(attribute.Name)) {
                    WriteNumberingAttribute(writer, element, attribute, scope);
                }
            }
            foreach (XAttribute attribute in element.Attributes()) {
                if (!attribute.IsNamespaceDeclaration && attribute.Name.Namespace == MarkupCompatibilityNamespace) WriteNumberingAttribute(writer, element, attribute, scope);
            }
        }
        foreach (XNode node in element.Nodes()) {
            switch (node) {
                case XElement child:
                    WriteNumberingElement(writer, child, scope, ChildKind(kind, child));
                    break;
                case XCData data:
                    writer.WriteCData(data.Value);
                    break;
                case XText value:
                    writer.WriteString(value.Value);
                    break;
                case XComment comment:
                    writer.WriteComment(comment.Value);
                    break;
                case XProcessingInstruction instruction:
                    writer.WriteProcessingInstruction(instruction.Target, instruction.Data);
                    break;
            }
        }
        writer.WriteEndElement();
    }

    private static void WriteNumberingAttribute(XmlTextWriter writer, XElement element, XAttribute attribute, XElement scope) {
        string attributeNamespace = attribute.Name.NamespaceName;
        string prefix = attributeNamespace.Length == 0 ? string.Empty
            : attribute.Name.Namespace == XNamespace.Xml ? "xml"
            : PrefixOf(element, attribute.Name.Namespace, scope);
        writer.WriteAttributeString(prefix, attribute.Name.LocalName, attributeNamespace, attribute.Value);
    }

    private static string PrefixOf(XElement element, XNamespace namespaceName, XElement scope) =>
        element.GetPrefixOfNamespace(namespaceName) ?? scope.GetPrefixOfNamespace(namespaceName) ?? string.Empty;
}
