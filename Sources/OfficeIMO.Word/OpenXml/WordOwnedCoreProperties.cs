using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Globalization;
using System.Runtime.CompilerServices;
using System.Xml;

namespace OfficeIMO.Word.OpenXml;

internal enum WordCoreProperty {
    Creator, Title, Subject, Keywords, Description, LastModifiedBy,
    Created, Modified, LastPrinted, Revision, Category, Version,
    Identifier, Language, ContentType, ContentStatus
}

/// <summary>Reads and edits the core properties part of a Word package.</summary>
internal static class WordOwnedCoreProperties {
    private const int Core = OfficeXmlNamespaces.CoreProperties;
    private const int Dublin = OfficeXmlNamespaces.DublinCore;
    private const int Terms = OfficeXmlNamespaces.DublinCoreTerms;
    private static readonly string[] CoreRelationship = { OfficeOpcPackage.CorePropertiesRelationshipType };

    internal static bool IsCoreDate(WordCoreProperty property) =>
        property is WordCoreProperty.Created or WordCoreProperty.Modified or WordCoreProperty.LastPrinted;

    private static readonly ConditionalWeakTable<OfficeXmlTree, Dictionary<WordCoreProperty, object>> OwnedCoreProperties = new();

    // Keep an assigned value in memory. The package encoding normalizes date kinds and ignores whitespace-only text on reopen.
    private static readonly ConditionalWeakTable<OfficeXmlTree, Dictionary<WordCoreProperty, object>> EditedProperties = new();

    internal static object? Read(WordPackageModel model, WordCoreProperty property) {
        OfficeXmlNode root = GetRoot(model, create: false);
        if (root.Tree is not { } tree) return null;
        var values = tree.Version == 0 ? OwnedCoreProperties.GetValue(tree, ReadOwnedCoreProperties) : ReadOwnedCoreProperties(tree);
        if (EditedProperties.TryGetValue(tree, out var edits) && edits.TryGetValue(property, out object? edited)) return edited;
        return values.TryGetValue(property, out object? value) ? value : null;
    }

    /// <summary>
    /// Reads a property for display. A damaged part gives the values that can still be read, or null, so a document opens
    /// whatever its properties hold. Updating fields and changing properties use the strict <see cref="Read"/>.
    /// </summary>
    internal static object? ReadShown(WordPackageModel model, WordCoreProperty property) {
        try {
            return Read(model, property);
        } catch (Exception exception) when (IsDamagedPart(exception)) {
            (int ns, string name) = Names[(int)property];
            OfficeXmlNode element = FindReadableRoot(model).Child(ns, name);
            if (element.IsNone) return null;
            string text = element.InnerText ?? string.Empty;
            if (!IsCoreDate(property)) return text;
            return DateTime.TryParseExact(text.Trim(), CorePropertyTimestampFormats, CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTime date) ? date : null;
        }
    }

    /// <summary>Whether the core properties part, or one of several, is missing although the package refers to it, or does not follow the format.</summary>
    internal static bool IsDamaged(WordPackageModel model) {
        try {
            _ = Read(model, WordCoreProperty.Title);
            return WordOwnedSave.RelatedPartNames(model, sourcePart: null, CoreRelationship).Any(target => !model.Package.PartExists(target));
        } catch (Exception exception) when (IsDamagedPart(exception)) {
            return true;
        }
    }

    // A part over the character limit is not damaged, so the limit is reported as such.
    private static bool IsDamagedPart(Exception exception) => exception is InvalidDataException
        || exception is XmlException xml && !OfficeInvalidFile.IsXmlCharacterLimit(xml);

    // The first part that is XML at all.
    private static OfficeXmlNode FindReadableRoot(WordPackageModel model) {
        foreach (string target in WordOwnedSave.RelatedParts(model, sourcePart: null, CoreRelationship)) {
            try {
                OfficeXmlTree tree = model.Package.GetXml(target);
                return new OfficeXmlNode(tree, tree.Root);
            } catch (Exception exception) when (IsDamagedPart(exception)) {
                // The next part may be readable.
            }
        }
        return default;
    }

    internal static void Write(WordPackageModel model, WordCoreProperty property, object? value) {
        OfficeXmlNode root = GetRoot(model, create: value != null);
        if (root.Tree is not { } tree) return;
        _ = Read(model, property);
        (int ns, string name) = Names[(int)property];
        OfficeXmlNode element = root.Child(ns, name);
        if (value == null) {
            if (element.IsNone) return;
            element.Remove();
            if (EditedProperties.TryGetValue(tree, out var edits)) edits.Remove(property);
        } else {
            if (element.IsNone) element = root.Append(root.CreateElement(ns, name));
            if (ns == Terms) {
                WordXmlNodes.SetAttribute(element, "xsi", "http://www.w3.org/2001/XMLSchema-instance", "type", "dcterms:W3CDTF");
                element.DeclareNamespace("dcterms", "http://purl.org/dc/terms/");
            }
            if (value is DateTime date) {
                element.SetInnerText(date.ToUniversalTime().ToString("yyyy-MM-dd'T'HH:mm:ss.fffffff'Z'", CultureInfo.InvariantCulture));
            } else {
                element.SetInnerText((string)value);
            }
            EditedProperties.GetOrCreateValue(tree)[property] = value;
        }
        model.MarkChanged();
    }

    internal static OfficeXmlNode GetRoot(WordPackageModel model, bool create) {
        string[] targets = WordOwnedSave.RelatedParts(model, sourcePart: null, CoreRelationship).Take(2).ToArray();
        if (targets.Length > 1) throw new XmlException("The package has more than one core properties part.");
        if (targets.Length != 0) {
            OfficeXmlTree existing = model.Package.GetXml(targets[0]);
            return new OfficeXmlNode(existing, existing.Root);
        }
        if (!create) return default;

        const string contentType = "application/vnd.openxmlformats-package.core-properties+xml";
        const string extension = "psmdcp";
        string name = "/package/services/metadata/core-properties/" + Guid.NewGuid().ToString("N") + "." + extension;
        model.Package.AddDefaultContentType(extension, contentType);
        const string markup = "\uFEFF<?xml version=\"1.0\" encoding=\"utf-8\"?><coreProperties"
            + " xmlns:dc=\"http://purl.org/dc/elements/1.1/\""
            + " xmlns:dcterms=\"http://purl.org/dc/terms/\""
            + " xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\""
            + " xmlns=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\"></coreProperties>";
        model.Package.CreateBinaryPart(name, null, Encoding.UTF8.GetBytes(markup));
        OfficeXmlTree tree = model.Package.GetXml(name);
        if (model.Package.GetContentType(name) != contentType) model.Package.SetOverride(name, contentType);
        model.Package.AddRelationship(null, OfficeOpcPackage.CorePropertiesRelationshipType, name,
            id: OfficeOpcEditablePackage.RandomRelationshipId());
        return new OfficeXmlNode(tree, tree.Root);
    }

    private static Dictionary<WordCoreProperty, object> ReadOwnedCoreProperties(OfficeXmlTree tree) {
        var root = new OfficeXmlNode(tree, tree.Root);
        if (!root.Is(Core, "coreProperties") || WordXmlNodes.AnyAttribute(root, (_, _, _) => true))
            throw new XmlException("Invalid core properties element.");

        var values = new Dictionary<WordCoreProperty, object>();
        for (int node = tree.FirstChildOf(tree.Root); node != OfficeXmlTree.NoNode; node = tree.NextSiblingOf(node)) {
            if (tree.KindOf(node) == OfficeXmlTreeNodeKind.Text) {
                if (tree.IsCData(node) || !IsCoreXmlWhitespace(tree.GetText(node)))
                    throw new XmlException("Expected a core property element.");
                continue;
            }

            var element = new OfficeXmlNode(tree, node);
            WordCoreProperty? property = IdentifyWordCoreProperty(element);
            if (property is not { } key || values.ContainsKey(key))
                throw new XmlException($"Unexpected core property '{element.LocalName}'.");

            ValidateCorePropertyAttributes(element);
            string text = ReadCorePropertyText(tree, node);
            if (!IsCoreDate(key)) {
                values.Add(key, text);
            } else if (DateTime.TryParseExact(text, CorePropertyTimestampFormats, CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTime date)) {
                values.Add(key, date);
            } else {
                throw new XmlException($"Core property '{element.LocalName}' does not contain a valid package timestamp.");
            }
        }
        return values;
    }

    private static string ReadCorePropertyText(OfficeXmlTree tree, int property) {
        string? value = null;
        for (int node = tree.FirstChildOf(property); node != OfficeXmlTree.NoNode; node = tree.NextSiblingOf(node)) {
            if (tree.KindOf(node) != OfficeXmlTreeNodeKind.Text || tree.IsCData(node))
                throw new XmlException("Core properties can only contain plain text.");

            string text = tree.GetText(node);
            if (IsCoreXmlWhitespace(text)) continue;
            if (value != null) throw new XmlException("A core property cannot contain multiple text nodes.");
            value = text;
        }
        return value ?? string.Empty;
    }

    private static bool IsCoreXmlWhitespace(string value) => value.All(character => character is ' ' or '\t' or '\r' or '\n');

    private static void ValidateCorePropertyAttributes(OfficeXmlNode property) {
        if (property.NamespaceId != Terms) {
            if (WordXmlNodes.AnyAttribute(property, (_, _, _) => true))
                throw new XmlException($"Unexpected attribute on core property '{property.LocalName}'.");
            return;
        }

        const string schemaInstance = "http://www.w3.org/2001/XMLSchema-instance";
        const string terms = "http://purl.org/dc/terms/";
        var attributes = WordXmlNodes.Attributes(property);
        if (attributes.Count == 1 && attributes[0].NamespaceUri == schemaInstance && attributes[0].LocalName == "type") {
            string type = attributes[0].Value;
            int colon = type.IndexOf(':');
            if (colon > 0 && type.Substring(colon + 1) == "W3CDTF" &&
                property.LookupNamespace(type.Substring(0, colon)) == terms) return;
        }
        throw new XmlException($"Core property '{property.LocalName}' requires a Dublin Core timestamp type.");
    }

    private static readonly (int Namespace, string Name)[] Names = {
        (Dublin, "creator"), (Dublin, "title"), (Dublin, "subject"), (Core, "keywords"),
        (Dublin, "description"), (Core, "lastModifiedBy"), (Terms, "created"), (Terms, "modified"),
        (Core, "lastPrinted"), (Core, "revision"), (Core, "category"), (Core, "version"),
        (Dublin, "identifier"), (Dublin, "language"), (Core, "contentType"), (Core, "contentStatus")
    };

    private static WordCoreProperty? IdentifyWordCoreProperty(OfficeXmlNode element) {
        for (int index = 0; index < Names.Length; index++) {
            (int ns, string name) = Names[index];
            if (element.Is(ns, name)) return (WordCoreProperty)index;
        }
        return null;
    }

    private static readonly string[] CorePropertyTimestampFormats = CreateCorePropertyTimestampFormats();

    private static string[] CreateCorePropertyTimestampFormats() {
        const string time = "yyyy-MM-ddTHH:mm:ss";
        var formats = new List<string>();
        for (int decimals = 0; decimals <= 7; decimals++) {
            string format = decimals == 0 ? time : time + "." + new string('f', decimals);
            string signed = @"\-" + format;
            // The package reader also accepts a leading minus and excludes a lone fractional digit without a zone on unsigned dates.
            if (decimals != 1) formats.Add(format);
            formats.Add(format + "Z");
            formats.Add(format + "zzz");
            formats.Add(signed);
            formats.Add(signed + "Z");
            formats.Add(signed + "zzz");
        }
        return formats.ToArray();
    }

}
