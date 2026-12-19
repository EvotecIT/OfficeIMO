using System.Globalization;
using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;

namespace OfficeIMO.PowerPoint.OpenXml;

/// <summary>
/// Structural checks of a presentation package: relationships, part content types and root elements, markup
/// compatibility, presentation slide and master identifiers, slide size, relationship references in markup and the
/// values of common DrawingML and PresentationML attributes. Element order and full schema content models are not checked.
/// </summary>
internal sealed class PowerPointPackageValidator {
    internal const int MaxFindings = 1000;

    private const int Mc = OfficeXmlNamespaces.MarkupCompatibility;
    private const int P = OfficeXmlNamespaces.PresentationML;
    private const int A = OfficeXmlNamespaces.DrawingML;
    private const int R = OfficeXmlNamespaces.Relationships;

    private const long MaximumCoordinate = 27273042316900L;
    private const long MinimumSlideExtent = 914400L;
    private const long MaximumSlideExtent = 51206400L;
    private const uint MinimumSlideId = 256U;
    private const uint MinimumMasterId = 2147483648U;

    // Namespaces Office 2007 understands beyond ECMA-376: Dublin Core and XML Schema instance types in the core
    // properties, VML, the legacy Office namespaces and ink.
    private static readonly HashSet<string> LegacyNamespaces = new(StringComparer.Ordinal) {
        "http://purl.org/dc/elements/1.1/",
        "http://purl.org/dc/terms/",
        "http://purl.org/dc/dcmitype/",
        "http://www.w3.org/2001/XMLSchema-instance",
        "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
        "urn:schemas-microsoft-com:vml",
        "urn:schemas-microsoft-com:office:office",
        "urn:schemas-microsoft-com:office:powerpoint",
        "http://schemas.microsoft.com/ink/2010/main",
        "http://www.w3.org/2003/InkML",
        "http://www.w3.org/2003/04/emma"
    };

    private readonly LegacyPptPackageView _view;
    private readonly OfficeOpenXmlFileFormatVersion _target;
    private readonly List<OfficeOpenXmlValidationError> _findings = new();

    private PowerPointPackageValidator(LegacyPptPackageView view, OfficeOpenXmlFileFormatVersion target) {
        _view = view;
        _target = target;
    }

    internal static List<OfficeOpenXmlValidationError> Validate(Stream package, OfficeOpenXmlFileFormatVersion target,
        long maximumCharactersInPart = 0) {
        LegacyPptPackageView view;
        try {
            view = LegacyPptPackageView.Open(package, leaveOpen: true, maximumCharactersInPart);
        } catch (Exception exception) when (exception is InvalidDataException or XmlException or IOException) {
            return new List<OfficeOpenXmlValidationError> {
                Finding("package", OfficeOpenXmlValidationErrorType.Package, "The package could not be read: " + exception.Message, null, null)
            };
        }
        using (view) {
            var validator = new PowerPointPackageValidator(view, target);
            try {
                validator.Run();
            } catch (FindingLimitReachedException) {
            } catch (Exception exception) when (exception is InvalidDataException or XmlException or IOException) {
                // Relationship parts are read lazily, so a malformed one surfaces here. Keep what was already found.
                validator._findings.Add(Finding("package", OfficeOpenXmlValidationErrorType.Package,
                    "The package could not be read: " + exception.Message, null, null));
            }
            return validator._findings;
        }
    }

    private void Run() {
        CheckRelationships(null);
        if (_view.Presentation.IsNone) {
            Add("package-main-part", OfficeOpenXmlValidationErrorType.Package, "The package has no presentation part.", null, null);
            return;
        }

        IReadOnlyList<LegacyPptPackageParts.Part> parts;
        try {
            parts = _view.PackageParts;
        } catch (IOException exception) {
            Add("package", OfficeOpenXmlValidationErrorType.Package, exception.Message, null, null);
            return;
        }

        foreach (LegacyPptPartView part in _view.ReachableParts()) {
            if (string.IsNullOrEmpty(part.ContentType))
                Add("content-type", OfficeOpenXmlValidationErrorType.Package, "The part has no content type.", part.Name, null);
            CheckRelationships(part.Name);
        }

        foreach (LegacyPptPackageParts.Part part in parts) {
            if (!part.Definition.Typed || !part.Definition.Markup) continue;
            OfficeXmlNode root;
            try {
                root = part.ReadRoot();
            } catch (Exception exception) when (exception is OfficeLimitExceededException or XmlException or InvalidDataException) {
                Add("xml", OfficeOpenXmlValidationErrorType.Schema, exception.Message, part.View.Name, null);
                continue;
            }
            if (root.IsNone) continue;
            new PartWalk(this, part.View.Name, root.Tree!).Run();
            if (root.Tree!.IsElement(root.Node, P, "presentation")) CheckPresentation(part.View.Name, root.Tree, root.Node);
        }
    }

    private void CheckRelationships(string? sourcePart) {
        var ids = new HashSet<string>(StringComparer.Ordinal);
        string relationshipsPart = OfficeOpcPartNames.GetRelationshipsPartName(sourcePart);
        foreach (LegacyPptRelationshipView relationship in _view.RelationshipsOf(sourcePart)) {
            string path = "/Relationships/Relationship[@Id='" + relationship.Id + "']";
            if (!IsNcName(relationship.Id))
                Add("relationship-id", OfficeOpenXmlValidationErrorType.Package, "The relationship ID '" + relationship.Id + "' is not a valid XML ID.", relationshipsPart, path);
            else if (!ids.Add(relationship.Id))
                Add("relationship-id-duplicate", OfficeOpenXmlValidationErrorType.Package, "The relationship ID '" + relationship.Id + "' is used more than once.", relationshipsPart, path);
            if (relationship.Type.Length == 0 || relationship.Target.Length == 0)
                Add("relationship", OfficeOpenXmlValidationErrorType.Package, "The relationship has no type or target.", relationshipsPart, path);
            else if (!relationship.IsExternal && relationship.TargetPart.IsNone)
                Add("relationship-target", OfficeOpenXmlValidationErrorType.Package,
                    "The relationship targets the missing part '" + relationship.Target + "'.", relationshipsPart, path);
            else if (!relationship.IsExternal && ExpectedContentTypes(relationship, sourcePart == null) is { } expected
                && Array.IndexOf(expected, relationship.TargetPart.ContentType ?? string.Empty) < 0)
                Add("content-type", OfficeOpenXmlValidationErrorType.Package,
                    "The part '" + relationship.TargetPart.Name + "' has the content type '" + relationship.TargetPart.ContentType
                    + "', which its relationship type does not allow.", relationshipsPart, path);
        }
    }

    private const string PresentationContentType = "application/vnd.openxmlformats-officedocument.presentationml.";

    // Every presentation subtype the library loads and saves.
    private static readonly string[] MainContentTypes =
        PowerPointDocument.PresentationSubtypes.ContentTypes.Select(subtype => subtype.ContentType).ToArray();

    // The content types the presentation's own relationship types require. Other relationships stay unchecked.
    private static readonly (string Type, string[] ContentTypes)[] PresentationContentTypes = {
        (LegacyPptPackageView.SlideRelationshipType, new[] { PresentationContentType + "slide+xml" }),
        (LegacyPptPackageView.SlideLayoutRelationshipType, new[] { PresentationContentType + "slideLayout+xml" }),
        (LegacyPptPackageView.SlideMasterRelationshipType, new[] { PresentationContentType + "slideMaster+xml" }),
        (LegacyPptPackageView.NotesSlideRelationshipType, new[] { PresentationContentType + "notesSlide+xml" }),
        (LegacyPptPackageView.NotesMasterRelationshipType, new[] { PresentationContentType + "notesMaster+xml" }),
        (LegacyPptPackageView.HandoutMasterRelationshipType, new[] { PresentationContentType + "handoutMaster+xml" }),
        (LegacyPptPackageView.ThemeRelationshipType, new[] { "application/vnd.openxmlformats-officedocument.theme+xml" })
    };

    private static string[]? ExpectedContentTypes(LegacyPptRelationshipView relationship, bool packageLevel) {
        if (packageLevel) return relationship.IsType(LegacyPptPackageView.OfficeDocumentRelationshipType) ? MainContentTypes : null;
        foreach (var (type, contentTypes) in PresentationContentTypes) {
            if (relationship.IsType(type)) return contentTypes;
        }
        return null;
    }

    private void CheckPresentation(string partName, OfficeXmlTree tree, int root) {
        // Duplicate IDs are reported with the relationships; the first one wins here, as readers resolve it.
        var relationships = new Dictionary<string, LegacyPptRelationshipView>(StringComparer.Ordinal);
        foreach (LegacyPptRelationshipView relationship in _view.RelationshipsOf(partName)) {
            if (!relationships.ContainsKey(relationship.Id)) relationships.Add(relationship.Id, relationship);
        }

        var slideIds = new HashSet<uint>();
        int list = tree.FindChild(root, P, "sldIdLst");
        if (list != OfficeXmlTree.NoNode) {
            for (int entry = tree.FindChild(list, P, "sldId"); entry != OfficeXmlTree.NoNode; entry = tree.FindNextSibling(entry, P, "sldId")) {
                string path = PathOf(tree, entry);
                if (!TryReadUInt(tree, entry, "id", out uint id) || id < MinimumSlideId || id >= MinimumMasterId)
                    Add("slide-id", OfficeOpenXmlValidationErrorType.Schema, "The slide ID must be between 256 and 2147483647.", partName, path);
                else if (!slideIds.Add(id))
                    Add("slide-id-duplicate", OfficeOpenXmlValidationErrorType.Semantic, "The slide ID " + id + " is used more than once.", partName, path);
                CheckListedRelationship(tree, entry, relationships, LegacyPptPackageView.SlideRelationshipType, partName, path);
            }
        }

        var masterIds = new HashSet<uint>();
        list = tree.FindChild(root, P, "sldMasterIdLst");
        if (list != OfficeXmlTree.NoNode) {
            for (int entry = tree.FindChild(list, P, "sldMasterId"); entry != OfficeXmlTree.NoNode; entry = tree.FindNextSibling(entry, P, "sldMasterId")) {
                string path = PathOf(tree, entry);
                if (tree.GetAttribute(entry, OfficeXmlNamespaces.None, "id") != null) {
                    if (!TryReadUInt(tree, entry, "id", out uint id) || id < MinimumMasterId)
                        Add("slide-master-id", OfficeOpenXmlValidationErrorType.Schema, "The slide master ID must be at least 2147483648.", partName, path);
                    else if (!masterIds.Add(id))
                        Add("slide-master-id-duplicate", OfficeOpenXmlValidationErrorType.Semantic, "The slide master ID " + id + " is used more than once.", partName, path);
                }
                LegacyPptPartView master = CheckListedRelationship(tree, entry, relationships, LegacyPptPackageView.SlideMasterRelationshipType, partName, path);
                if (!master.IsNone) CheckLayoutIds(master, masterIds);
            }
        }

        int size = tree.FindChild(root, P, "sldSz");
        if (size != OfficeXmlTree.NoNode) {
            foreach (string name in new[] { "cx", "cy" }) {
                if (!TryReadLong(tree.GetAttribute(size, OfficeXmlNamespaces.None, name), out long value) || value < MinimumSlideExtent || value > MaximumSlideExtent)
                    Add("slide-size", OfficeOpenXmlValidationErrorType.Schema,
                        "The slide size attribute '" + name + "' must be between 914400 and 51206400.", partName, PathOf(tree, size));
            }
        }
    }

    // Slide master and layout IDs share one range and must not repeat across masters.
    private void CheckLayoutIds(LegacyPptPartView master, HashSet<uint> ids) {
        OfficeXmlNode root;
        try {
            root = master.Root;
        } catch (Exception exception) when (exception is OfficeLimitExceededException or XmlException or InvalidDataException) {
            return;
        }
        if (root.IsNone || !root.Tree!.IsElement(root.Node, P, "sldMaster")) return;
        OfficeXmlTree tree = root.Tree;
        int list = tree.FindChild(root.Node, P, "sldLayoutIdLst");
        if (list == OfficeXmlTree.NoNode) return;
        for (int entry = tree.FindChild(list, P, "sldLayoutId"); entry != OfficeXmlTree.NoNode; entry = tree.FindNextSibling(entry, P, "sldLayoutId")) {
            if (tree.GetAttribute(entry, OfficeXmlNamespaces.None, "id") == null) continue;
            string path = PathOf(tree, entry);
            if (!TryReadUInt(tree, entry, "id", out uint id) || id < MinimumMasterId)
                Add("slide-layout-id", OfficeOpenXmlValidationErrorType.Schema, "The slide layout ID must be at least 2147483648.", master.Name, path);
            else if (!ids.Add(id))
                Add("slide-layout-id-duplicate", OfficeOpenXmlValidationErrorType.Semantic,
                    "The slide layout ID " + id + " repeats a slide master or layout ID.", master.Name, path);
        }
    }

    private LegacyPptPartView CheckListedRelationship(OfficeXmlTree tree, int entry,
        Dictionary<string, LegacyPptRelationshipView> relationships, string type, string partName, string path) {
        string? id = tree.GetAttribute(entry, R, "id");
        if (id == null || id.Length == 0) {
            Add("required-attribute", OfficeOpenXmlValidationErrorType.Schema, "The required attribute 'r:id' is missing.", partName, path);
            return default;
        }
        // A missing relationship is reported with the other relationship references.
        if (!relationships.TryGetValue(id, out LegacyPptRelationshipView relationship)) return default;
        if (!relationship.IsType(type)) {
            Add("relationship-type", OfficeOpenXmlValidationErrorType.Semantic,
                "The relationship '" + id + "' does not have the type '" + type + "'.", partName, path);
            return default;
        }
        return relationship.TargetPart;
    }

    private sealed class PartWalk {
        private readonly PowerPointPackageValidator _owner;
        private readonly string _partName;
        private readonly OfficeXmlTree _tree;
        private readonly HashSet<string> _relationshipIds;

        internal PartWalk(PowerPointPackageValidator owner, string partName, OfficeXmlTree tree) {
            _owner = owner;
            _partName = partName;
            _tree = tree;
            _relationshipIds = new HashSet<string>(owner._view.RelationshipsOf(partName).Select(relationship => relationship.Id), StringComparer.Ordinal);
        }

        internal void Run() {
            var pending = new Stack<(int Node, IgnorableScope? Scope, bool Opaque)>();
            pending.Push((_tree.Root, null, false));
            while (pending.Count != 0) {
                (int node, IgnorableScope? scope, bool opaque) = pending.Pop();
                scope = ReadCompatibilityAttributes(node, scope);

                if (_tree.IsElement(node, Mc, "AlternateContent")) {
                    int selected = CheckAlternateContent(node);
                    if (selected != OfficeXmlTree.NoNode) {
                        IgnorableScope? branchScope = ReadCompatibilityAttributes(selected, scope);
                        CheckRelationshipReferences(selected);
                        PushChildren(selected, branchScope, opaque);
                    }
                    continue;
                }

                string uri = _tree.Namespaces.GetUri(_tree.NamespaceOf(node));
                if (!opaque && !_owner.Understands(uri)) {
                    if (!IgnorableScope.Contains(scope, uri))
                        _owner.Add("unknown-element", OfficeOpenXmlValidationErrorType.Schema,
                            "The element '" + uri + ":" + _tree.LocalNameOf(node) + "' is not understood by the target Office version and is not ignorable.",
                            _partName, PathOf(_tree, node));
                    // An ignored wrapper named in mc:ProcessContent is dropped, but its children stay in the document.
                    // mc:PreserveElements wins: a preserved wrapper is kept as it is and its content is not processed.
                    else if (IgnorableScope.ProcessesContent(scope, uri, _tree.LocalNameOf(node))
                        && !IgnorableScope.Preserves(scope, uri, _tree.LocalNameOf(node)))
                        PushChildren(node, scope, opaque);
                    continue;
                }

                // Ignored elements are dropped before anything reads their relationships, so only surviving ones are checked.
                CheckRelationshipReferences(node);
                if (!opaque) {
                    CheckAttributes(node, scope);
                    CheckTypedAttributes(node);
                }
                // Extension payloads are opaque: their content is defined by the extension, not by this part's schema.
                bool extension = _tree.LocalNameOf(node) == "extLst" && OfficeXmlNamespaces.IsEcma376(_tree.NamespaceOf(node));
                PushChildren(node, scope, opaque || extension);
            }

            void PushChildren(int parent, IgnorableScope? scope, bool opaque) {
                var children = new List<int>();
                for (int child = _tree.FirstChildOf(parent); child != OfficeXmlTree.NoNode; child = _tree.NextSiblingOf(child)) {
                    if (_tree.KindOf(child) == OfficeXmlTreeNodeKind.Element) children.Add(child);
                }
                for (int index = children.Count - 1; index >= 0; index--) pending.Push((children[index], scope, opaque));
            }
        }

        private IgnorableScope? ReadCompatibilityAttributes(int node, IgnorableScope? scope) {
            foreach (string attribute in new[] { "Ignorable", "ProcessContent", "PreserveElements", "PreserveAttributes", "MustUnderstand" }) {
                if (_tree.GetAttribute(node, Mc, attribute) is not { } value) continue;
                foreach (string item in value.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)) {
                    int colon = item.IndexOf(':');
                    string prefix = colon < 0 ? item : item.Substring(0, colon);
                    string? uri = _tree.LookupNamespace(node, prefix);
                    if (uri == null) {
                        _owner.Add("mc-prefix", OfficeOpenXmlValidationErrorType.MarkupCompatibility,
                            "The prefix '" + prefix + "' in mc:" + attribute + " is not declared.", _partName, PathOf(_tree, node));
                        continue;
                    }
                    if (attribute == "Ignorable") scope = new IgnorableScope(scope, uri);
                    else if (attribute is "ProcessContent" or "PreserveElements")
                        scope = new IgnorableScope(scope, uri, colon < 0 ? "*" : item.Substring(colon + 1),
                            attribute == "ProcessContent" ? IgnorableRule.ProcessContent : IgnorableRule.PreserveElements);
                    else if (attribute == "MustUnderstand" && !_owner.Understands(uri))
                        _owner.Add("mc-must-understand", OfficeOpenXmlValidationErrorType.MarkupCompatibility,
                            "The namespace '" + uri + "' must be understood but is not supported by the target Office version.", _partName, PathOf(_tree, node));
                }
            }
            return scope;
        }

        // Returns the branch the target Office version selects, or none.
        private int CheckAlternateContent(int node) {
            int selected = OfficeXmlTree.NoNode;
            bool fallback = false;
            bool choices = false;
            for (int child = _tree.FirstChildOf(node); child != OfficeXmlTree.NoNode; child = _tree.NextSiblingOf(child)) {
                if (_tree.KindOf(child) != OfficeXmlTreeNodeKind.Element) continue;
                string path = PathOf(_tree, child);
                if (_tree.IsElement(child, Mc, "Choice")) {
                    choices = true;
                    if (fallback)
                        _owner.Add("mc-choice-order", OfficeOpenXmlValidationErrorType.MarkupCompatibility, "mc:Choice must come before mc:Fallback.", _partName, path);
                    string? requires = _tree.GetAttribute(child, OfficeXmlNamespaces.None, "Requires");
                    if (string.IsNullOrWhiteSpace(requires)) {
                        _owner.Add("mc-requires", OfficeOpenXmlValidationErrorType.MarkupCompatibility, "mc:Choice has no Requires attribute.", _partName, path);
                        continue;
                    }
                    bool supported = true;
                    foreach (string prefix in requires!.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)) {
                        string? uri = _tree.LookupNamespace(child, prefix);
                        if (uri == null) {
                            _owner.Add("mc-prefix", OfficeOpenXmlValidationErrorType.MarkupCompatibility,
                                "The prefix '" + prefix + "' in mc:Choice Requires is not declared.", _partName, path);
                            supported = false;
                        } else if (!_owner.Understands(uri)) supported = false;
                    }
                    if (supported && selected == OfficeXmlTree.NoNode) selected = child;
                } else if (_tree.IsElement(child, Mc, "Fallback")) {
                    if (fallback)
                        _owner.Add("mc-fallback", OfficeOpenXmlValidationErrorType.MarkupCompatibility, "mc:AlternateContent has more than one mc:Fallback.", _partName, path);
                    else if (selected == OfficeXmlTree.NoNode) selected = child;
                    fallback = true;
                } else {
                    _owner.Add("mc-alternate-content", OfficeOpenXmlValidationErrorType.MarkupCompatibility,
                        "mc:AlternateContent may contain only mc:Choice and mc:Fallback.", _partName, path);
                }
            }
            if (!choices)
                _owner.Add("mc-alternate-content", OfficeOpenXmlValidationErrorType.MarkupCompatibility,
                    "mc:AlternateContent has no mc:Choice.", _partName, PathOf(_tree, node));
            return selected;
        }

        private void CheckAttributes(int node, IgnorableScope? scope) {
            for (int index = 0; index < _tree.AttributeCountOf(node); index++) {
                OfficeXmlName name = _tree.AttributeNameAt(node, index);
                if (name.NamespaceId is OfficeXmlNamespaces.None or OfficeXmlNamespaces.Xmlns or Mc) continue;
                string uri = _tree.Namespaces.GetUri(name.NamespaceId);
                if (_owner.Understands(uri) || IgnorableScope.Contains(scope, uri)) continue;
                _owner.Add("unknown-attribute", OfficeOpenXmlValidationErrorType.Schema,
                    "The attribute '" + uri + ":" + name.LocalName + "' is not understood by the target Office version and is not ignorable.",
                    _partName, PathOf(_tree, node));
            }
        }

        private void CheckRelationshipReferences(int node) {
            for (int index = 0; index < _tree.AttributeCountOf(node); index++) {
                OfficeXmlName name = _tree.AttributeNameAt(node, index);
                if (name.NamespaceId != R) continue;
                string value = _tree.AttributeValueAt(node, index);
                if (value.Length == 0 || _relationshipIds.Contains(value)) continue;
                _owner.Add("relationship-reference", OfficeOpenXmlValidationErrorType.Semantic,
                    "The relationship '" + value + "' referenced by attribute 'r:" + name.LocalName + "' does not exist.", _partName, PathOf(_tree, node));
            }
        }

        private void CheckTypedAttributes(int node) {
            int ns = _tree.NamespaceOf(node);
            if (ns != A && ns != P) return;
            switch (_tree.LocalNameOf(node)) {
                case "off" or "chOff" when ns == A:
                    Coordinate("x", required: true, -MaximumCoordinate, MaximumCoordinate);
                    Coordinate("y", required: true, -MaximumCoordinate, MaximumCoordinate);
                    break;
                case "ext" or "chExt" when ns == A && _tree.GetAttribute(node, OfficeXmlNamespaces.None, "uri") == null:
                    Coordinate("cx", required: true, 0, MaximumCoordinate);
                    Coordinate("cy", required: true, 0, MaximumCoordinate);
                    break;
                case "cNvPr":
                    Coordinate("id", required: true, 0, uint.MaxValue);
                    if (_tree.GetAttribute(node, OfficeXmlNamespaces.None, "name") == null) Required("name");
                    break;
                case "rPr" or "defRPr" or "endParaRPr" when ns == A:
                    Coordinate("sz", required: false, 100, 400000);
                    break;
                case "ln" when ns == A:
                    Coordinate("w", required: false, 0, 20116800);
                    break;
                case "srgbClr" when ns == A:
                    string? color = _tree.GetAttribute(node, OfficeXmlNamespaces.None, "val");
                    if (color == null) Required("val");
                    else if (color.Length != 6 || !color.All(Uri.IsHexDigit)) Invalid("val", color);
                    break;
            }

            void Coordinate(string attribute, bool required, long minimum, long maximum) {
                string? value = _tree.GetAttribute(node, OfficeXmlNamespaces.None, attribute);
                if (value == null) {
                    if (required) Required(attribute);
                } else if (!TryReadLong(value, out long number) || number < minimum || number > maximum) Invalid(attribute, value);
            }

            void Required(string attribute) => _owner.Add("required-attribute", OfficeOpenXmlValidationErrorType.Schema,
                "The required attribute '" + attribute + "' is missing.", _partName, PathOf(_tree, node));

            void Invalid(string attribute, string value) => _owner.Add("attribute-value", OfficeOpenXmlValidationErrorType.Schema,
                "The attribute '" + attribute + "' has an invalid value '" + value + "'.", _partName, PathOf(_tree, node));
        }
    }

    private sealed class IgnorableScope {
        private readonly IgnorableScope? _parent;
        private readonly string _uri;
        private readonly string _localName;
        private readonly IgnorableRule _rule;

        internal IgnorableScope(IgnorableScope? parent, string uri, string localName = "*", IgnorableRule rule = IgnorableRule.Ignorable) {
            _parent = parent;
            _uri = uri;
            _localName = localName;
            _rule = rule;
        }

        internal static bool Contains(IgnorableScope? scope, string uri) {
            for (; scope != null; scope = scope._parent) {
                if (scope._rule == IgnorableRule.Ignorable && string.Equals(scope._uri, uri, StringComparison.Ordinal)) return true;
            }
            return false;
        }

        internal static bool ProcessesContent(IgnorableScope? scope, string uri, string localName) =>
            Names(scope, IgnorableRule.ProcessContent, uri, localName);

        internal static bool Preserves(IgnorableScope? scope, string uri, string localName) =>
            Names(scope, IgnorableRule.PreserveElements, uri, localName);

        private static bool Names(IgnorableScope? scope, IgnorableRule rule, string uri, string localName) {
            for (; scope != null; scope = scope._parent) {
                if (scope._rule == rule && string.Equals(scope._uri, uri, StringComparison.Ordinal)
                    && (scope._localName == "*" || string.Equals(scope._localName, localName, StringComparison.Ordinal))) return true;
            }
            return false;
        }
    }

    private enum IgnorableRule { Ignorable, ProcessContent, PreserveElements }

    private bool Understands(string uri) =>
        LegacyNamespaces.Contains(uri) || PowerPointMarkupCompatibility.UnderstandsNamespace(uri, _target);

    private void Add(string id, OfficeOpenXmlValidationErrorType type, string description, string? partName, string? path) {
        _findings.Add(Finding(id, type, description, partName, path));
        if (_findings.Count >= MaxFindings) throw new FindingLimitReachedException();
    }

    internal static OfficeOpenXmlValidationError Finding(string id, OfficeOpenXmlValidationErrorType type, string description,
        string? partName, string? path) =>
        new(id, type, description, path, partName, nodeName: null, relatedPartUri: null, relatedNodeName: null);

    private static string PathOf(OfficeXmlTree tree, int node) {
        var segments = new List<string>();
        for (int current = node; current != OfficeXmlTree.NoNode; current = tree.ParentOf(current)) {
            if (tree.KindOf(current) != OfficeXmlTreeNodeKind.Element) continue;
            int position = 1;
            int name = tree.UriIdOf(current);
            string local = tree.LocalNameOf(current);
            int parent = tree.ParentOf(current);
            if (parent != OfficeXmlTree.NoNode) {
                for (int sibling = tree.FirstChildOf(parent); sibling != current && sibling != OfficeXmlTree.NoNode; sibling = tree.NextSiblingOf(sibling)) {
                    if (tree.KindOf(sibling) == OfficeXmlTreeNodeKind.Element && tree.UriIdOf(sibling) == name && tree.LocalNameOf(sibling) == local) position++;
                }
            }
            string? prefix = tree.PrefixOf(current);
            segments.Add((string.IsNullOrEmpty(prefix) ? local : prefix + ":" + local) + "[" + position.ToString(CultureInfo.InvariantCulture) + "]");
        }
        segments.Reverse();
        return "/" + string.Join("/", segments);
    }

    private static bool TryReadUInt(OfficeXmlTree tree, int node, string attribute, out uint value) =>
        uint.TryParse(tree.GetAttribute(node, OfficeXmlNamespaces.None, attribute), XmlIntegerStyle, CultureInfo.InvariantCulture, out value);

    private static bool TryReadLong(string? value, out long number) =>
        long.TryParse(value, XmlIntegerStyle, CultureInfo.InvariantCulture, out number);

    // XML Schema integers allow a leading sign and collapse surrounding whitespace.
    private const NumberStyles XmlIntegerStyle = NumberStyles.AllowLeadingSign | NumberStyles.AllowLeadingWhite | NumberStyles.AllowTrailingWhite;

    private static bool IsNcName(string value) {
        if (value.Length == 0) return false;
        try {
            XmlConvert.VerifyNCName(value);
            return true;
        } catch (XmlException) {
            return false;
        }
    }

    private sealed class FindingLimitReachedException : Exception {
    }
}
