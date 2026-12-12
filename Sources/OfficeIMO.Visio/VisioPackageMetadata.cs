using System.Text.RegularExpressions;
using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;
using Xml = OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces;

namespace OfficeIMO.Visio;

/// <summary>
/// Reads the content-types catalog and the relationship parts of a Visio package as the Open Packaging Conventions
/// schemas define them. Anything else in them is rejected, because a save would otherwise drop it without notice.
/// </summary>
internal static class VisioPackageMetadata {
    private const string Token = @"[!#$%&'*+\-.^_`|~0-9A-Za-z]+";
    // A quoted value may escape any character, the quote included. The alternatives never match the same character, so
    // a value that fails is not tried in more than one way.
    private const string QuotedValue = "\"(?:[^\"\\\\]|\\\\.)*\"";
    private static readonly Regex MediaType = new(
        "^" + Token + "/" + Token + @"(?:[ \t]*;[ \t]*" + Token + "=(?:" + Token + "|" + QuotedValue + "))*\\z",
        RegexOptions.CultureInvariant | RegexOptions.Singleline, TimeSpan.FromSeconds(1));

    private enum TargetMode { Internal, External }

    /// <summary>
    /// Checks the catalog. Returns the content type of each override by its exact part name when names that differ
    /// only in case have different types, and null for every other catalog.
    /// </summary>
    internal static Dictionary<string, string>? ReadContentTypes(OfficeXmlTree tree) {
        const string part = OfficeOpcEditablePackage.ContentTypesPartName;
        RequireRoot(tree, Xml.ContentTypes, "Types", part);
        var extensions = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var overrides = new Dictionary<string, string>(StringComparer.Ordinal);
        var types = new Dictionary<string, string>(OfficeAsciiIgnoreCaseComparer.Instance);
        bool differ = false;
        for (int node = tree.FirstChildOf(tree.Root); node != OfficeXmlTree.NoNode; node = tree.NextSiblingOf(node)) {
            if (IsWhitespace(tree, node)) continue;
            bool isDefault = tree.IsElement(node, Xml.ContentTypes, "Default");
            if (!isDefault && !tree.IsElement(node, Xml.ContentTypes, "Override")) throw Invalid(part, "has unexpected content");
            string key = isDefault ? "Extension" : "PartName";
            RequireEmptyElement(tree, node, part, key, "ContentType");
            string name = Required(tree, node, key, part);
            string contentType = tree.GetAttribute(node, Xml.None, "ContentType") ?? throw Invalid(part, "has no content type for '" + name + "'");
            if (contentType.Length != 0 && !MediaType.IsMatch(contentType)) throw Invalid(part, "has the invalid content type '" + contentType + "'");
            if (!IsPartName(isDefault ? "/part." + name : name)) throw Invalid(part, "has the invalid name '" + name + "'");
            if (isDefault) {
                if (!extensions.Add(name)) throw Invalid(part, "repeats the extension '" + name + "'");
                continue;
            }
            if (overrides.ContainsKey(name)) throw Invalid(part, "repeats the part '" + name + "'");
            overrides.Add(name, contentType);
            if (types.TryGetValue(name, out string? other)) differ |= !string.Equals(other, contentType, StringComparison.OrdinalIgnoreCase);
            else types.Add(name, contentType);
        }
        return differ ? overrides : null;
    }

    /// <summary>The relationships of a relationships part by id, in stored order in <paramref name="all"/>.</summary>
    internal static Dictionary<string, OfficeOpcRelationship> ReadRelationships(OfficeXmlTree tree, string part, List<OfficeOpcRelationship> all) {
        RequireRoot(tree, Xml.PackageRelationships, "Relationships", part);
        string? directory = OfficeOpcPartNames.GetRelationshipSourceDirectory(part);
        var byId = new Dictionary<string, OfficeOpcRelationship>(StringComparer.Ordinal);
        for (int node = tree.FirstChildOf(tree.Root); node != OfficeXmlTree.NoNode; node = tree.NextSiblingOf(node)) {
            if (IsWhitespace(tree, node)) continue;
            if (!tree.IsElement(node, Xml.PackageRelationships, "Relationship")) throw Invalid(part, "has unexpected content");
            RequireEmptyElement(tree, node, part, "Id", "Type", "Target", "TargetMode");
            string id = Required(tree, node, "Id", part);
            string type = Required(tree, node, "Type", part);
            string target = Required(tree, node, "Target", part);
            if (!IsXmlName(id)) throw Invalid(part, "has the invalid relationship id '" + id + "'");
            if (string.IsNullOrWhiteSpace(type)) throw Invalid(part, "has no type for the relationship '" + id + "'");
            bool external = ReadTargetMode(tree.GetAttribute(node, Xml.None, "TargetMode"), id, part) == TargetMode.External;
            var relationship = new OfficeOpcRelationship(directory, id, type, target, external);
            if (external ? !Uri.TryCreate(target, UriKind.RelativeOrAbsolute, out _) : !IsInternalTarget(relationship))
                throw Invalid(part, "has the invalid target '" + target + "'");
            if (byId.ContainsKey(id)) throw Invalid(part, "repeats the relationship id '" + id + "'");
            byId.Add(id, relationship);
            all.Add(relationship);
        }
        return byId;
    }

    internal static bool IsRelationshipsContentType(string contentType) {
        int parameters = contentType.IndexOf(';');
        string type = parameters < 0 ? contentType : contentType.Substring(0, parameters).TrimEnd();
        return type.Equals(OfficeOpcContentTypes.Relationships, StringComparison.OrdinalIgnoreCase);
    }

    // Numbers and surrounding space are accepted, as earlier versions did.
    private static TargetMode ReadTargetMode(string? value, string id, string part) {
        if (value == null) return TargetMode.Internal;
        return Enum.TryParse(value, out TargetMode mode) && mode is TargetMode.Internal or TargetMode.External
            ? mode
            : throw Invalid(part, "has the invalid target mode '" + value + "' for the relationship '" + id + "'");
    }

    private static bool IsInternalTarget(OfficeOpcRelationship relationship) {
        string target = relationship.Target;
        // A rooted path is a part name here, though some platforms read it as an absolute file URI.
        if (target[0] != '/' && (!Uri.TryCreate(target, UriKind.RelativeOrAbsolute, out Uri? uri) || uri.IsAbsoluteUri)) return false;
        int suffix = target.IndexOfAny(new[] { '?', '#' });
        string path = suffix < 0 ? target : target.Substring(0, suffix);
        string last = path.Substring(path.LastIndexOf('/') + 1);
        if (path.Length != 0 && last is "" or "." or "..") return false;
        return relationship.TargetPartName is not { } name || OfficeOpcPartNames.GetRelationshipSourceDirectory(name) == null;
    }

    private static bool IsXmlName(string value) {
        try {
            XmlConvert.VerifyNCName(value);
            return true;
        } catch (XmlException) {
            return false;
        }
    }

    // Beyond the path rules every package shares, a name in the catalog is a URI that escapes only what needs it.
    private static bool IsPartName(string name) {
        if (!OfficeOpcPartNames.IsCanonicalPartPath(name)) return false;
        for (int index = 0; index < name.Length; index++) {
            char value = name[index];
            if (value == '%') {
                if (index + 2 >= name.Length || !OfficeOpcPartNames.IsPartIdentityHexDigit(name[index + 1]) ||
                    !OfficeOpcPartNames.IsPartIdentityHexDigit(name[index + 2])) return false;
                if (IsUnreserved((char)Convert.ToInt32(name.Substring(index + 1, 2), 16))) return false;
                index += 2;
            } else if (!IsUnreserved(value) && "/!$&'()*+,;=:@[]".IndexOf(value) < 0) {
                return false;
            }
        }
        return true;
    }

    private static bool IsUnreserved(char value) =>
        value is >= 'a' and <= 'z' or >= 'A' and <= 'Z' or >= '0' and <= '9' or '-' or '.' or '_' or '~';

    private static bool IsWhitespace(OfficeXmlTree tree, int node) =>
        tree.KindOf(node) == OfficeXmlTreeNodeKind.Text && !tree.IsCData(node) && string.IsNullOrWhiteSpace(tree.GetText(node));

    private static void RequireRoot(OfficeXmlTree tree, int namespaceId, string name, string part) {
        if (!tree.IsElement(tree.Root, namespaceId, name)) throw Invalid(part, "has no '" + name + "' root element");
        RequireAttributes(tree, tree.Root, part);
    }

    private static void RequireEmptyElement(OfficeXmlTree tree, int node, string part, params string[] attributes) {
        RequireAttributes(tree, node, part, attributes);
        for (int child = tree.FirstChildOf(node); child != OfficeXmlTree.NoNode; child = tree.NextSiblingOf(child)) {
            if (!IsWhitespace(tree, child)) throw Invalid(part, "has content inside '" + tree.LocalNameOf(node) + "'");
        }
    }

    private static void RequireAttributes(OfficeXmlTree tree, int node, string part, params string[] allowed) {
        for (int index = 0; index < tree.AttributeCountOf(node); index++) {
            ref readonly OfficeXmlName name = ref tree.AttributeNameAt(node, index);
            if (name.NamespaceId == Xml.Xmlns || name.NamespaceId == Xml.None && Array.IndexOf(allowed, name.LocalName) >= 0) continue;
            throw Invalid(part, "has the unexpected attribute '" + name.LocalName + "' on '" + tree.LocalNameOf(node) + "'");
        }
    }

    private static string Required(OfficeXmlTree tree, int node, string attribute, string part) =>
        tree.GetAttribute(node, Xml.None, attribute) is { Length: > 0 } value
            ? value
            : throw Invalid(part, "has no '" + attribute + "' on '" + tree.LocalNameOf(node) + "'");

    private static InvalidDataException Invalid(string part, string problem) => new("The Visio package part '" + part + "' " + problem + ".");
}
