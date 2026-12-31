using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        private const string CorePropertiesRelationshipType = OfficeOpcPackage.CorePropertiesRelationshipType;
        private const string ApplicationPropertiesPartName = "/docProps/app.xml";
        private const string SchemaInstanceNamespace = "http://www.w3.org/2001/XMLSchema-instance";
        private const string DateTermsNamespace = "http://purl.org/dc/terms/";

        private Dictionary<string, DateTime?>? _packageDateOverrides;

        internal string? ReadBuiltinProperty(int propertyNamespace, string name) =>
            ReadDirectPropertyText(GetShownCoreProperties(out _).Child(propertyNamespace, name));

        /// <summary>Whether the core properties part is missing or does not follow the format, so <see cref="Properties"/> shows only what can be read.</summary>
        internal bool HasDamagedCoreProperties {
            get {
                _ = GetShownCoreProperties(out bool damaged);
                return damaged;
            }
        }

        // A damaged part gives the values that can still be read. Setters and saving keep the strict check.
        private OfficeXmlNode GetShownCoreProperties(out bool damaged) {
            if (GetPackage(edit: false) == null) throw new InvalidOperationException("The presentation cannot be read.");
            damaged = !TryGetPackagePropertyRoot(core: true, edit: false, create: false, out OfficeXmlNode root);
            return root;
        }

        internal void WriteBuiltinProperty(int propertyNamespace, string name, string? value) {
            OfficeXmlNode root = GetPackagePropertyRoot(core: true, edit: true, create: value != null);
            if (root.IsNone) return;
            SetCoreProperty(root, propertyNamespace, name, value);
            MarkPackageEdited();
        }

        internal DateTime? ReadBuiltinDateProperty(int propertyNamespace, string name) {
            OfficeXmlNode root = GetShownCoreProperties(out bool damaged);
            if (_packageDateOverrides?.TryGetValue(name, out DateTime? assigned) == true) return assigned;
            if (ReadDirectPropertyText(root.Child(propertyNamespace, name)) is not { } text) return null;
            if (damaged && !TryReadPackageDate(text, out _)) return null;
            DateTime date = XmlConvert.ToDateTime(text, XmlDateTimeSerializationMode.RoundtripKind);
            return date.Kind == DateTimeKind.Utc ? date.ToLocalTime() : date;
        }

        internal void WriteBuiltinDateProperty(int propertyNamespace, string name, DateTime? value) {
            OfficeXmlNode root = GetPackagePropertyRoot(core: true, edit: true, create: value.HasValue);
            if (root.IsNone) return;
            SetCoreProperty(root, propertyNamespace, name, value.HasValue ? FormatPackageDate(value.Value) : null);
            RememberAssignedPackageDate(name, value);
            MarkPackageEdited();
        }

        // Setters return the original value until the caller reloads the presentation, including its DateTime kind.
        private void RememberAssignedPackageDate(string name, DateTime? value) =>
            (_packageDateOverrides ??= new Dictionary<string, DateTime?>(StringComparer.Ordinal))[name] = value;

        private static bool TryReadPackageDate(string? text, out DateTime date) {
            date = default;
            if (text == null) return false;
            try {
                date = XmlConvert.ToDateTime(text, XmlDateTimeSerializationMode.RoundtripKind);
                return true;
            } catch (FormatException) {
                return false;
            }
        }

        internal string ReadApplicationProperty(string name) =>
            ReadDirectPropertyText(GetPackagePropertyRoot(core: false, edit: false, create: false)
                .Child(OfficeXmlNamespaces.ExtendedProperties, name)) ?? string.Empty;

        // A presentation format set by the caller is kept by saving, which otherwise names the slide size.
        private bool _presentationFormatSet;

        internal void WriteApplicationProperty(string name, string? value) {
            OfficeXmlNode root = GetPackagePropertyRoot(core: false, edit: true, create: true);
            SetApplicationProperty(root, name, value);
            if (string.Equals(name, "PresentationFormat", StringComparison.Ordinal)) {
                _presentationFormatSet = !string.IsNullOrEmpty(value);
            }
            MarkPackageEdited();
        }

        private OfficeXmlNode GetPackagePropertyRoot(bool core, bool edit, bool create) {
            if (GetPackage(edit) == null)
                throw new InvalidOperationException(edit ? "The presentation cannot be edited." : "The presentation cannot be read.");
            return TryGetPackagePropertyRoot(core, edit, create, out OfficeXmlNode root)
                ? root : throw new InvalidDataException("The presentation's package properties could not be read.");
        }

        private static string? ReadDirectPropertyText(OfficeXmlNode property) => property.Tree?.GetInnerText(property.Node);

        private bool TryGetPackagePropertyRoot(bool core, bool edit, bool create, out OfficeXmlNode root) {
            root = default;
            if (GetPackage(edit) is not { } package) return false;
            if (!TryReadPropertyPartNames(package, out string? applicationPart, out string? corePart)) return false;
            if ((core ? corePart : applicationPart) is { } name) {
                if (GetPackageXml(name, enforceCharacterLimit: !core) is not { } tree) return false;
                root = new OfficeXmlNode(tree, tree.Root);
                return core ? IsValidCoreProperties(root) : root.Is(OfficeXmlNamespaces.ExtendedProperties, "Properties");
            }

            if (!create) return true;
            root = core ? CreateCorePropertiesPart(package) : CreateApplicationPropertiesPart(package, useGeneratedRelationshipId: _strictSource);
            return true;
        }

        private static bool TryReadPropertyPartNames(OfficeOpcEditablePackage package, out string? application, out string? core,
            bool exactType = false) {
            application = null;
            core = null;
            string part = OfficeOpcPartNames.GetRelationshipsPartName(null);
            if (!package.PartExists(part)) return true;
            OfficeXmlTree tree = package.GetXml(part);
            for (int node = tree.FindChild(tree.Root, OfficeXmlNamespaces.PackageRelationships, "Relationship"); node != OfficeXmlTree.NoNode;
                 node = tree.FindNextSibling(node, OfficeXmlNamespaces.PackageRelationships, "Relationship")) {
                string type = tree.GetAttribute(node, OfficeXmlNamespaces.None, "Type") ?? string.Empty;
                if (!exactType) type = OfficeXmlNamespaces.NormalizeRelationshipType(type);
                if (type != ExtendedPropertiesRelationshipType && type != CorePropertiesRelationshipType) continue;
                bool external = string.Equals(tree.GetAttribute(node, OfficeXmlNamespaces.None, "TargetMode"), "External", StringComparison.OrdinalIgnoreCase);
                RejectExternalCoreProperties(type, external);
                string? target = external ? null : OfficeOpcPartNames.ResolveRelationshipTarget(part,
                    tree.GetAttribute(node, OfficeXmlNamespaces.None, "Target"));
                if (!RecordPropertyPart(type, target, ref application, ref core)) {
                    return !exactType && TryReadPropertyPartNames(package, out application, out core, exactType: true);
                }
            }
            return true;
        }

        private static bool TryReadPropertyPartNames(OfficeOpcPackage package, out string? application, out string? core) {
            application = null;
            core = null;
            foreach (OfficeOpcRelationship relationship in package.GetRelationships(null)) {
                if (relationship.Type != ExtendedPropertiesRelationshipType && relationship.Type != CorePropertiesRelationshipType) continue;
                RejectExternalCoreProperties(relationship.Type, relationship.IsExternal);
                if (!RecordPropertyPart(relationship.Type, relationship.TargetPartName, ref application, ref core)) {
                    // A saved Strict source can carry an opaque Strict application edge alongside the new one.
                    return TryReadExactPackagePropertyPartNames(package, out application, out core);
                }
            }
            return true;
        }

        private static bool TryReadExactPackagePropertyPartNames(OfficeOpcPackage package, out string? application, out string? core) {
            application = core = null;
            string part = OfficeOpcPartNames.GetRelationshipsPartName(null);
            OfficeXmlPullReader reader = package.OpenXml(part, out OfficePooledBytes content, processMarkupCompatibility: false);
            using (content) {
                while (reader.Read()) {
                    if (reader.Depth != 2 || reader.NodeKind != OfficeXmlNodeKind.StartElement ||
                        !reader.IsElement(OfficeXmlNamespaces.PackageRelationships, "Relationship") ||
                        !reader.TryGetAttribute(OfficeXmlNamespaces.None, "Type", out string type) ||
                        type != ExtendedPropertiesRelationshipType && type != CorePropertiesRelationshipType) continue;
                    if (!reader.TryGetAttribute(OfficeXmlNamespaces.None, "Id", out string id)) return false;
                    OfficeOpcRelationship? relationship = package.FindRelationship(null, id);
                    RejectExternalCoreProperties(type, relationship?.IsExternal == true);
                    if (!RecordPropertyPart(type, relationship?.TargetPartName, ref application, ref core)) return false;
                }
            }
            return true;
        }

        private static bool RecordPropertyPart(string type, string? target, ref string? application, ref string? core) {
            ref string? previous = ref (type == CorePropertiesRelationshipType ? ref core : ref application);
            if (previous != null || target == null) return false;
            previous = target;
            return true;
        }

        private static void RejectExternalCoreProperties(string relationshipType, bool external) {
            if (external && relationshipType == CorePropertiesRelationshipType)
                throw new InvalidDataException("The presentation core properties relationship must target a package part.");
        }

        private static bool IsValidCoreProperties(OfficeXmlNode root) {
            if (!root.Is(OfficeXmlNamespaces.CoreProperties, "coreProperties") || root.HasAttributes) return false;
            var seen = new HashSet<string>(StringComparer.Ordinal);
            foreach (OfficeXmlNode property in root.Children()) {
                string name = property.LocalName;
                if (!seen.Add(name) || property.FirstChild.Exists) return false;
                switch (property.NamespaceId) {
                    case OfficeXmlNamespaces.DublinCore when name is "creator" or "description" or "identifier" or "language" or "subject" or "title":
                    case OfficeXmlNamespaces.CoreProperties when name is "category" or "contentStatus" or "contentType" or "keywords" or "lastModifiedBy" or "revision" or "version":
                        if (property.HasAttributes) return false;
                        break;
                    case OfficeXmlNamespaces.DublinCoreTerms when name is "created" or "modified":
                        if (!HasCoreDateType(property) || !TryReadPackageDate(ReadDirectPropertyText(property)!, out _)) return false;
                        break;
                    case OfficeXmlNamespaces.CoreProperties when name == "lastPrinted":
                        if (property.HasAttributes || !TryReadPackageDate(ReadDirectPropertyText(property)!, out _)) return false;
                        break;
                    default:
                        return false;
                }
            }
            return true;
        }

        private static bool HasCoreDateType(OfficeXmlNode date) {
            if (date.Attribute(SchemaInstanceNamespace, "type") is not { } type || !type.EndsWith(":W3CDTF", StringComparison.Ordinal)) return false;
            int colon = type.IndexOf(':');
            if (colon <= 0 || type.Length - colon != 7 || date.LookupNamespace(type.Substring(0, colon)) != DateTermsNamespace) return false;
            foreach (var attribute in date.Attributes()) {
                if (attribute.NamespaceUri != SchemaInstanceNamespace || attribute.LocalName != "type") return false;
            }
            return true;
        }

        private static OfficeXmlNode CreateApplicationPropertiesPart(OfficeOpcEditablePackage package, bool useGeneratedRelationshipId = false) {
            string name = ApplicationPropertiesPartName;
            bool occupied = package.PartExists(name);
            if (occupied) {
                int sequence = 1;
                name = NextFreePartName(package, "/docProps/app", ".xml", ref sequence);
            }
            OfficeXmlTree application = package.CreateXmlPart(name, PowerPointPackageModel.ExtendedPropertiesContentType,
                OfficeXmlNamespaces.ExtendedProperties, "Properties");
            package.AddRelationship(null, ExtendedPropertiesRelationshipType, name,
                id: useGeneratedRelationshipId || occupied ? OfficeOpcEditablePackage.RandomRelationshipId() : null);
            return new OfficeXmlNode(application, application.Root);
        }

        private static OfficeXmlNode CreateCorePropertiesPart(OfficeOpcEditablePackage package) {
            const string contentType = "application/vnd.openxmlformats-package.core-properties+xml";
            string name = "/package/services/metadata/core-properties/" + Guid.NewGuid().ToString("N") + ".psmdcp";
            OfficeXmlTree core = package.CreateXmlPart(name, contentType, OfficeXmlNamespaces.CoreProperties, "coreProperties");
            package.AddRelationship(null, CorePropertiesRelationshipType, name);
            return new OfficeXmlNode(core, core.Root);
        }

        private static void EnsureApplicationProperty(OfficeXmlNode root, string name, string value) {
            if (root.Child(OfficeXmlNamespaces.ExtendedProperties, name).IsNone) SetApplicationProperty(root, name, value);
        }

        private static void SetApplicationProperty(OfficeXmlNode root, string name, string? value) {
            OfficeXmlNode child = root.Child(OfficeXmlNamespaces.ExtendedProperties, name);
            if (child.IsNone) {
                child = root.CreateElement(OfficeXmlNamespaces.ExtendedProperties, name);
                // A missing property is inserted after the first recognized property. Unknown markup keeps its place.
                OfficeXmlNode first = root.FirstChild;
                while (first.Exists && !IsApplicationProperty(first)) first = first.NextSibling;
                child = first.Exists ? first.InsertAfterSelf(child) : root.Append(child);
            }
            if (!string.Equals(ReadDirectPropertyText(child), value, StringComparison.Ordinal)) child.SetInnerText(value ?? string.Empty);
        }

        private static bool IsApplicationProperty(OfficeXmlNode property) =>
            property.NamespaceId == OfficeXmlNamespaces.ExtendedProperties && property.LocalName is
                "Template" or "Manager" or "Company" or "Pages" or "Words" or "Characters" or "PresentationFormat" or
                "Lines" or "Paragraphs" or "Slides" or "Notes" or "TotalTime" or "HiddenSlides" or "MMClips" or "ScaleCrop" or
                "HeadingPairs" or "TitlesOfParts" or "LinksUpToDate" or "CharactersWithSpaces" or "SharedDoc" or "HyperlinkBase" or
                "HLinks" or "HyperlinksChanged" or "DigSig" or "Application" or "AppVersion" or "DocSecurity";

        private static void SetCoreProperty(OfficeXmlNode root, int propertyNamespace, string name, string? value) {
            OfficeXmlNode child = root.Child(propertyNamespace, name);
            if (value == null) {
                child.Remove();
                return;
            }

            if (child.IsNone) {
                child = root.Append(root.CreateElement(propertyNamespace, name));
                if (propertyNamespace == OfficeXmlNamespaces.DublinCoreTerms) {
                    if (child.LookupNamespace("dcterms") != DateTermsNamespace) child.DeclareNamespace("dcterms", DateTermsNamespace);
                    if (child.LookupNamespace("xsi") != SchemaInstanceNamespace) child.DeclareNamespace("xsi", SchemaInstanceNamespace);
                    child.SetAttribute(SchemaInstanceNamespace, "type", "dcterms:W3CDTF");
                }
            }
            if (!string.Equals(ReadDirectPropertyText(child), value, StringComparison.Ordinal)) child.SetInnerText(value);
        }
    }
}
