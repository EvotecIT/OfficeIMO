using System.Text;
using System.Xml;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint;

public sealed partial class PowerPointDocument {
    private const string StrictNamespacePrefix = "http://purl.oclc.org/ooxml/";
    private const string NamespaceDeclarationUri = "http://www.w3.org/2000/xmlns/";
    private bool _strictSource;
    private HashSet<string>? _opaqueCopiedPartNames;

    /// <summary>Writes the established Transitional form of a saved Strict presentation from its owned package.</summary>
    private static IReadOnlyDictionary<string, OfficeOpcEditablePackage.OutputPart> CreateStrictSaveProjection(
        OfficeOpcEditablePackage package, IReadOnlyDictionary<string, OfficeOpcEditablePackage.OutputPart>? previous,
        HashSet<string>? partsToTranslate = null, HashSet<string>? opaqueCopiedPartNames = null) {
        var result = new Dictionary<string, OfficeOpcEditablePackage.OutputPart>(OfficeAsciiIgnoreCaseComparer.Instance);
        if (previous != null) {
            foreach (var part in previous) result.Add(part.Key, part.Value);
        }
        foreach (string name in package.PartNames) {
            string? savedName = name;
            OfficeXmlTree? existing = null;
            if (result.TryGetValue(name, out OfficeOpcEditablePackage.OutputPart projected)) {
                savedName = projected.Name;
                existing = projected.Tree;
                if (savedName == null) continue;
            }
            if (name == "/_rels/.rels" || opaqueCopiedPartNames?.Contains(PartIdentity(name)) == true ||
                (partsToTranslate == null ? !MayProjectStrictXml(package, name) : !partsToTranslate.Contains(name))) continue;
            byte[] content = existing == null ? package.ReadPartBytesForSave(name) : existing.WriteFragment(existing.Root);
            byte[]? converted = ConvertStrictXml(content);
            if (converted != null)
                result[name] = new OfficeOpcEditablePackage.OutputPart(savedName, OfficeXmlTree.Parse(converted, converted.Length, package.Namespaces));
        }
        return result;
    }

    // Every root relationship takes its Transitional type, so the package properties and thumbnail stay related once
    // their parts are written in the Transitional form.
    private static void NormalizeStrictRootRelationships(OfficeOpcEditablePackage package) {
        OfficeXmlTree relationships = package.GetRelationships(null);
        var retyped = new List<int>();
        for (int node = relationships.FindChild(relationships.Root, OfficeXmlNamespaces.PackageRelationships, "Relationship");
             node != OfficeXmlTree.NoNode;
             node = relationships.FindNextSibling(node, OfficeXmlNamespaces.PackageRelationships, "Relationship")) {
            string? type = relationships.GetAttribute(node, OfficeXmlNamespaces.None, "Type");
            if (type == null) continue;
            string transitional = OfficeXmlNamespaces.NormalizeRelationshipType(type);
            if (ReferenceEquals(transitional, type)) continue;
            relationships.SetAttribute(node, OfficeXmlNamespaces.None, "Type", transitional);
            retyped.Add(node);
        }
        foreach (int node in retyped) {
            relationships.RemoveKeepingAdjacentMarkup(node);
            relationships.Append(relationships.Root, node);
        }
    }

    private static bool MayProjectStrictXml(OfficeOpcEditablePackage package, string name) {
        if (OfficeOpcPartNames.GetRelationshipSourceDirectory(name) != null) return true;
        string? type = package.GetContentType(name);
        return type != null && type.EndsWith("+xml", StringComparison.OrdinalIgnoreCase) &&
            (type.StartsWith("application/vnd.openxmlformats-officedocument.presentationml.", StringComparison.OrdinalIgnoreCase) ||
             type.StartsWith("application/vnd.openxmlformats-officedocument.drawingml.", StringComparison.OrdinalIgnoreCase) ||
             type is PowerPointPackageModel.CorePropertiesContentType or PowerPointPackageModel.ExtendedPropertiesContentType
                 or PowerPointPackageModel.ThemeContentType
                 or "application/vnd.openxmlformats-officedocument.themeOverride+xml"
                 or "application/vnd.openxmlformats-officedocument.custom-properties+xml");
    }

    private static byte[]? ConvertStrictXml(byte[] content) {
        using var source = new MemoryStream(content, writable: false);
        using var reader = XmlReader.Create(source, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null });
        using var output = new MemoryStream(content.Length);
        var writerOptions = new XmlWriterSettings { Encoding = new UTF8Encoding(false), OmitXmlDeclaration = true };
        bool changed = false;
        using (XmlWriter writer = XmlWriter.Create(output, writerOptions)) {
            while (reader.Read()) {
                switch (reader.NodeType) {
                    case XmlNodeType.Element:
                        bool relationship = reader.NamespaceURI == OfficeXmlNamespaces.KnownUri(OfficeXmlNamespaces.PackageRelationships) &&
                            reader.LocalName == "Relationship";
                        bool empty = reader.IsEmptyElement;
                        writer.WriteStartElement(reader.Prefix, reader.LocalName, ProjectNamespace(reader.NamespaceURI, ref changed));
                        if (reader.MoveToFirstAttribute()) {
                            do {
                                string value = reader.Value;
                                if (relationship && reader.NamespaceURI.Length == 0 && reader.LocalName == "Type") {
                                    string type = OfficeXmlNamespaces.NormalizeRelationshipType(value);
                                    changed |= type != value;
                                    value = type;
                                } else if (reader.NamespaceURI == NamespaceDeclarationUri) {
                                    value = ProjectNamespace(value, ref changed);
                                }
                                writer.WriteAttributeString(reader.Prefix, reader.LocalName,
                                    ProjectNamespace(reader.NamespaceURI, ref changed), value);
                            } while (reader.MoveToNextAttribute());
                            reader.MoveToElement();
                        }
                        if (empty) writer.WriteEndElement();
                        break;
                    case XmlNodeType.EndElement:
                        writer.WriteFullEndElement();
                        break;
                    case XmlNodeType.Text:
                        writer.WriteString(reader.Value);
                        break;
                    case XmlNodeType.SignificantWhitespace:
                    case XmlNodeType.Whitespace:
                        writer.WriteWhitespace(reader.Value);
                        break;
                    case XmlNodeType.CDATA:
                        writer.WriteCData(reader.Value);
                        break;
                    case XmlNodeType.Comment:
                        writer.WriteComment(reader.Value);
                        break;
                    case XmlNodeType.ProcessingInstruction:
                        writer.WriteProcessingInstruction(reader.Name, reader.Value);
                        break;
                }
            }
        }
        return changed ? output.ToArray() : null;
    }

    private static string ProjectNamespace(string uri, ref bool changed) {
        if (!uri.StartsWith(StrictNamespacePrefix, StringComparison.Ordinal) ||
            !OfficeXmlNamespaces.TryGetKnownId(uri, out int id) || OfficeXmlNamespaces.KnownUri(id) is not { } transitional) return uri;
        changed |= transitional != uri;
        return transitional;
    }
}
