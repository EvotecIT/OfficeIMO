using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word {
    internal sealed partial class WordDocumentMerge {
        // Style children that describe how a style is presented in the UI rather than how text is formatted.
        private static readonly HashSet<string> PresentationStyleChildren = new(StringComparer.Ordinal) {
            "name", "aliases", "basedOn", "next", "link", "autoRedefine", "hidden", "uiPriority", "semiHidden",
            "unhideWhenUsed", "qFormat", "locked", "personal", "personalCompose", "personalReply", "rsid"
        };

        private static readonly HashSet<string> StyleReferenceElements = new(StringComparer.Ordinal) {
            "pStyle", "rStyle", "tblStyle", "styleLink", "numStyleLink"
        };

        private const int MaximumMergeStyleDepth = 256;
        private static readonly OfficeXmlChildOrder StyleOrder = new(
            Enumerable.Repeat(W, 22).ToArray(),
            new[] { "name", "aliases", "basedOn", "next", "link", "autoRedefine", "hidden", "uiPriority", "semiHidden",
                "unhideWhenUsed", "qFormat", "locked", "personal", "personalCompose", "personalReply", "rsid", "pPr", "rPr", "tblPr", "trPr", "tcPr", "tblStylePr" });

        private readonly Dictionary<string, string> _styleMap = new(StringComparer.Ordinal);
        private readonly List<(OfficeXmlNode Source, string Id, string? Name, OfficeXmlNode Replaces)> _styleCopies = new();
        private OfficeXmlNode _sourceStyles;
        private OfficeXmlNode _destinationStyles;
        private bool _foldSourceDefaults;

        /// <summary>
        /// Maps source styles used by the appended content and their dependencies, copying or renaming where needed.
        /// </summary>
        private void PlanStyles(OfficeXmlNode sourceStyles) {
            _sourceStyles = sourceStyles;
            if (_sourceStyles.IsNone) {
                return;
            }

            _destinationStyles = EnsureDestinationStyles();
            Dictionary<string, OfficeXmlNode> sourceById = IndexStylesById(_sourceStyles);
            Dictionary<string, OfficeXmlNode> destinationById = IndexStylesById(_destinationStyles);
            var destinationByName = new Dictionary<string, OfficeXmlNode>(StringComparer.OrdinalIgnoreCase);
            foreach (OfficeXmlNode style in _destinationStyles.WElements("style")) {
                string? key = GetStyleNameKey(style);
                if (key != null && !destinationByName.ContainsKey(key)) {
                    destinationByName.Add(key, style);
                }
            }

            var usedIds = new HashSet<string>(destinationById.Keys, StringComparer.Ordinal);
            var usedNames = new HashSet<string>(
                _destinationStyles.WElements("style").Select(_ => _.WChild("name").WVal()).OfType<string>(),
                StringComparer.OrdinalIgnoreCase);

            WordStyleConflictMode mode = _options.StyleConflictMode;
            bool keepSourceLook = mode != WordStyleConflictMode.KeepTarget;
            _foldSourceDefaults = keepSourceLook &&
                !string.Equals(Canonicalize(_sourceStyles.WChild("docDefaults")), Canonicalize(_destinationStyles.WChild("docDefaults")), StringComparison.Ordinal);
            HashSet<string> usedSourceStyles = CollectUsedSourceStyles(sourceById);

            OfficeXmlNode FindMatch(OfficeXmlNode style) {
                string? key = GetStyleNameKey(style);
                if (key != null && destinationByName.TryGetValue(key, out OfficeXmlNode byName)) {
                    return byName;
                }

                string? id = style.WAttr("styleId");
                if (id != null && destinationById.TryGetValue(id, out OfficeXmlNode byId) && byId.WAttr("type") == style.WAttr("type")) {
                    return byId;
                }

                return default;
            }

            var overwritten = new HashSet<OfficeXmlNode>();
            var equivalence = new Dictionary<string, bool>(StringComparer.Ordinal);
            var comparing = new HashSet<string>(StringComparer.Ordinal);

            bool AreEquivalent(OfficeXmlNode source, OfficeXmlNode destination) {
                if (comparing.Count >= MaximumMergeStyleDepth)
                    throw new InvalidDataException($"Word style inheritance exceeds the supported limit of {MaximumMergeStyleDepth} levels.");
                string sourceId = source.WAttr("styleId")!;
                if (equivalence.TryGetValue(sourceId, out bool known)) {
                    return known;
                }

                if (!comparing.Add(sourceId)) {
                    return true;
                }

                bool result = CompareStyles(source, destination);
                comparing.Remove(sourceId);
                equivalence[sourceId] = result;
                return result;
            }

            bool CompareStyles(OfficeXmlNode source, OfficeXmlNode destination) {
                if (source.WAttr("type") != destination.WAttr("type")) {
                    return false;
                }

                string? sourceBase = source.WChild("basedOn").WVal();
                string? destinationBase = destination.WChild("basedOn").WVal();
                if (_foldSourceDefaults && sourceBase == null && source.WAttr("type") == "paragraph") {
                    // Root paragraph styles inherit the document defaults, which differ between the documents.
                    return false;
                }

                // List ids are package-local and equal ids need not describe equal lists.
                // Keep such styles separate unless list equivalence can be established.
                if (EnumerateImportedReferences(source).Any(element => element.Is(W, "numId")) ||
                    EnumerateImportedReferences(destination).Any(element => element.Is(W, "numId"))) {
                    return false;
                }

                if (!string.Equals(CanonicalizeStyle(source), CanonicalizeStyle(destination), StringComparison.Ordinal)) {
                    return false;
                }

                if (sourceBase == null || destinationBase == null) {
                    return sourceBase == null && destinationBase == null;
                }

                if (!sourceById.TryGetValue(sourceBase, out OfficeXmlNode sourceParent) ||
                    !destinationById.TryGetValue(destinationBase, out OfficeXmlNode destinationParent)) {
                    return string.Equals(sourceBase, destinationBase, StringComparison.Ordinal);
                }

                return FindMatch(sourceParent) == destinationParent && AreEquivalent(sourceParent, destinationParent);
            }

            foreach (OfficeXmlNode style in _sourceStyles.WElements("style")) {
                string? id = style.WAttr("styleId");
                if (string.IsNullOrEmpty(id) || !usedSourceStyles.Contains(id!) || _styleMap.ContainsKey(id!)) {
                    continue;
                }

                string sourceId = id!;
                OfficeXmlNode match = FindMatch(style);
                if (match.Exists) {
                    if (!keepSourceLook || AreEquivalent(style, match)) {
                        _styleMap[sourceId] = match.WAttr("styleId")!;
                        continue;
                    }

                    // Two source styles can match one destination style (one by name, one by id). The first replaces it and the
                    // others are copied under a new name: collapsing them would lose a definition, and a style based on
                    // the other would end up based on itself.
                    if (mode == WordStyleConflictMode.Overwrite && overwritten.Add(match)) {
                        _styleMap[sourceId] = match.WAttr("styleId")!;
                        _styleCopies.Add((style, match.WAttr("styleId")!, null, match));
                        continue;
                    }
                } else if (!IsNameTaken(style, usedNames) && usedIds.Add(sourceId)) {
                    string? name = style.WChild("name").WVal();
                    if (name != null) {
                        usedNames.Add(name);
                    }

                    _styleMap[sourceId] = sourceId;
                    _styleCopies.Add((style, sourceId, null, default));
                    continue;
                }

                (string newId, string newName) = CreateUniqueStyleIdentity(style, usedIds, usedNames);
                _styleMap[sourceId] = newId;
                _styleCopies.Add((style, newId, newName, default));
            }

            // A style an overwriting style is based on may itself map onto the overwritten style (it matched and was
            // shared). Keeping that mapping would base the new definition on itself, so such an ancestor is copied.
            foreach ((OfficeXmlNode overwriting, string target, _, OfficeXmlNode replaces) in _styleCopies.Where(copy => copy.Replaces.Exists).ToList()) {
                var visited = new HashSet<string>(StringComparer.Ordinal);
                string? ancestorId = overwriting.WChild("basedOn").WVal();
                while (ancestorId != null && visited.Add(ancestorId) && sourceById.TryGetValue(ancestorId, out OfficeXmlNode ancestor)) {
                    if (ancestor != overwriting && _styleMap.TryGetValue(ancestorId, out string? mapped) &&
                        string.Equals(mapped, target, StringComparison.Ordinal)) {
                        (string copyId, string copyName) = CreateUniqueStyleIdentity(ancestor, usedIds, usedNames);
                        _styleMap[ancestorId] = copyId;
                        _styleCopies.Add((ancestor, copyId, copyName, default));
                    }

                    ancestorId = ancestor.WChild("basedOn").WVal();
                }
            }
        }

        /// <summary>
        /// Copies the planned styles into the destination with their references repointed.
        /// Runs after numbering import so numbering references inside styles can be remapped.
        /// </summary>
        private void CommitStyles() {
            if (_destinationStyles.IsNone) {
                return;
            }

            var defaultTypes = new HashSet<string>(
                _destinationStyles.WElements("style").Where(IsDefaultStyle).Select(style => style.WAttr("type")).OfType<string>(),
                StringComparer.Ordinal);

            foreach ((OfficeXmlNode source, string id, string? name, OfficeXmlNode replaces) in _styleCopies) {
                OfficeXmlNode clone = source.Clone();
                clone.SetAttribute(W, "styleId", id);
                if (name != null) {
                    WordXmlEdits.ReplaceChild(clone, "name", StyleOrder, name);
                    clone.SetAttribute(W, "customStyle", "true");
                }

                string? type = clone.WAttr("type");
                if (replaces.Exists) {
                    // The destination keeps its default choice and its name.
                    string? originalDefault = replaces.WAttr("default");
                    clone.SetAttribute(W, "default", originalDefault == null ? null : IsDefaultStyle(replaces) ? "true" : "false");
                    OfficeXmlNode destinationName = replaces.WChild("name");
                    WordXmlEdits.RemoveChild(clone, "name");
                    if (destinationName.Exists) clone.InsertOrdered(destinationName.Clone(), StyleOrder);
                } else if (IsDefaultStyle(clone) && (type == null || !defaultTypes.Add(type))) {
                    clone.SetAttribute(W, "default", null);
                }

                foreach (string relationship in new[] { "basedOn", "next", "link" }) {
                    OfficeXmlNode reference = clone.WChild(relationship);
                    if (reference.WVal() is string value) reference.SetAttribute(W, "val", MapStyleId(value));
                }
                if (_foldSourceDefaults && clone.WChild("basedOn").IsNone && type == "paragraph") FoldSourceDocumentDefaults(clone);

                RemapNumberingReferences(clone);
                if (replaces.Exists) ReplaceDefinition(replaces, clone);
                else _destinationStyles.InsertBefore(clone, WordTableXml.TerminalExtension(_destinationStyles));
            }
        }

        private static bool IsDefaultStyle(OfficeXmlNode style) => style.WAttr("default") is "1" or "true" or "on";

        // Update the element in place to keep existing style wrappers attached.
        private static void ReplaceDefinition(OfficeXmlNode target, OfficeXmlNode definition) {
            MergeNamespaceDeclarations(definition, target);
            foreach (WordXmlAttribute attribute in WordXmlNodes.Attributes(target)) {
                WordXmlNodes.RemoveAttribute(target, attribute.NamespaceUri, attribute.LocalName);
            }
            foreach (WordXmlAttribute attribute in WordXmlNodes.Attributes(definition)) {
                WordXmlNodes.SetAttribute(target, attribute.Prefix, attribute.NamespaceUri, attribute.LocalName, attribute.Value);
            }
            foreach (OfficeXmlNode child in target.Elements().ToArray()) child.Remove();
            foreach (OfficeXmlNode child in definition.Elements().ToArray()) {
                child.Remove();
                target.Append(child);
            }
        }

        private string MapStyleId(string sourceId) {
            if (_styleMap.TryGetValue(sourceId, out string? mapped)) {
                return mapped;
            }

            return sourceId;
        }

        private void RemapStyleReferences(OfficeXmlNode root) {
            if (_styleMap.Count == 0) {
                return;
            }

            foreach (OfficeXmlNode element in EnumerateImportedReferences(root)) {
                if (element.NamespaceId != W ||
                    !StyleReferenceElements.Contains(element.LocalName)) {
                    continue;
                }

                string? value = element.WVal();
                if (value != null && _styleMap.TryGetValue(value, out string? mapped) &&
                    !string.Equals(value, mapped, StringComparison.Ordinal)) {
                    element.SetAttribute(W, "val", mapped);
                }
            }
        }

        /// <summary>
        /// Paragraphs and tables without an explicit style use the document default style. When the source default
        /// was imported under a different id, the appended content names it explicitly so its formatting is kept.
        /// </summary>
        private void ApplyImplicitDefaultStyles(IEnumerable<OfficeXmlNode> roots) {
            if (_sourceStyles.IsNone || _destinationStyles.IsNone) {
                return;
            }

            string? paragraphStyle = GetImportedDefaultStyle("paragraph");
            string? tableStyle = GetImportedDefaultStyle("table");
            if (paragraphStyle == null && tableStyle == null) {
                return;
            }

            foreach (OfficeXmlNode root in roots) {
                foreach (OfficeXmlNode element in EnumerateImportedReferences(root)) {
                    if (paragraphStyle != null && element.Is(W, "p")) {
                        OfficeXmlNode properties = element.GetOrPrependChild(W, "pPr");
                        if (properties.WChild("pStyle").IsNone) WordXmlEdits.ReplaceChild(properties, "pStyle", WPPrView.Order, paragraphStyle);
                    } else if (tableStyle != null && element.Is(W, "tbl")) {
                        OfficeXmlNode properties = element.GetOrPrependChild(W, "tblPr");
                        if (properties.WChild("tblStyle").IsNone) WordXmlEdits.ReplaceChild(properties, "tblStyle", WTblPrView.Order, tableStyle);
                    }
                }
            }
        }

        private string? GetImportedDefaultStyle(string type) {
            string? sourceDefault = GetDefaultStyleId(_sourceStyles, type);
            if (sourceDefault == null || !_styleMap.TryGetValue(sourceDefault, out string? mapped)) {
                return null;
            }

            string? destinationDefault = GetDefaultStyleId(_destinationStyles, type);
            if (string.Equals(mapped, destinationDefault, StringComparison.Ordinal)) {
                return null;
            }

            return mapped;
        }

        private static string? GetDefaultStyleId(OfficeXmlNode styles, string type) =>
            styles.WElements("style").FirstOrDefault(style => style.WAttr("type") == type && IsDefaultStyle(style)).WAttr("styleId");

        private void FoldSourceDocumentDefaults(OfficeXmlNode style) {
            OfficeXmlNode defaults = _sourceStyles.WChild("docDefaults");
            AddMissingChildren(style, "rPr", WRPrView.Order, defaults.WChild("rPrDefault").WChild("rPr"));
            AddMissingChildren(style, "pPr", WPPrView.Order, defaults.WChild("pPrDefault").WChild("pPr"));
        }

        private static void AddMissingChildren(OfficeXmlNode style, string name, OfficeXmlChildOrder order, OfficeXmlNode defaults) {
            if (defaults.FirstChild.IsNone) return;
            OfficeXmlNode target = style.GetOrAddChild(W, name, StyleOrder);
            foreach (OfficeXmlNode child in defaults.Children()) {
                if (order.RankOf(child.NamespaceId, child.LocalName) < 0 || target.Child(child.NamespaceId, child.LocalName).Exists) continue;
                target.InsertOrdered(child.Clone(), order);
            }
        }

        private HashSet<string> CollectUsedSourceStyles(Dictionary<string, OfficeXmlNode> sourceById) {
            var used = new HashSet<string>(StringComparer.Ordinal);
            void AddReferences(OfficeXmlNode root) {
                foreach (OfficeXmlNode element in EnumerateImportedReferences(root)) {
                    if (element.NamespaceId == W && StyleReferenceElements.Contains(element.LocalName) && element.WVal() is string value)
                        used.Add(value);
                }
            }

            AddReferences(_sourceView.Root);
            foreach (string type in new[] { WordPackageView.HeaderRelationshipType, WordPackageView.FooterRelationshipType,
                WordPackageView.FootnotesRelationshipType, WordPackageView.EndnotesRelationshipType,
                WordPackageView.CommentsRelationshipType, WordPackageView.NumberingRelationshipType }) {
                foreach (WordPartView part in _sourceView.Parts(type)) {
                    OfficeXmlNode root = part.RootIfLoaded;
                    if (root.IsNone) {
                        // A source story can hold unsaved edits. For other stories, read a detached tree so
                        // scanning for style references does not change the source package's loaded state.
                        byte[] content = part.ReadBytes();
                        OfficeXmlTree tree = OfficeXmlTree.Parse(content, content.Length, new OfficeXmlNamespaces.Table());
                        root = new OfficeXmlNode(tree, tree.Root);
                    }
                    AddReferences(root);
                }
            }

            foreach (OfficeXmlNode style in sourceById.Values) {
                if (IsDefaultStyle(style) && style.WAttr("styleId") is string id) {
                    used.Add(id);
                }
            }

            var pending = new Queue<string>(used);
            while (pending.Count > 0) {
                if (!sourceById.TryGetValue(pending.Dequeue(), out OfficeXmlNode style)) {
                    continue;
                }

                foreach (string? related in new[] { style.WChild("basedOn").WVal(), style.WChild("link").WVal(), style.WChild("next").WVal() }) {
                    if (!string.IsNullOrEmpty(related) && used.Add(related!)) {
                        pending.Enqueue(related!);
                    }
                }
            }

            return used;
        }

        /// <summary>
        /// OfficeXmlNode names are unique across style types, so a source style whose name a destination style of another
        /// type already uses is copied under a new name.
        /// </summary>
        private static bool IsNameTaken(OfficeXmlNode style, HashSet<string> usedNames) {
            string? name = style.WChild("name").WVal();
            return name != null && usedNames.Contains(name);
        }

        private static (string Id, string Name) CreateUniqueStyleIdentity(OfficeXmlNode style, HashSet<string> usedIds, HashSet<string> usedNames) {
            string baseId = style.WAttr("styleId")!;
            string baseName = style.WChild("name").WVal() ?? baseId;
            for (int suffix = 0; ; suffix++) {
                string id = baseId + "_" + suffix.ToString(System.Globalization.CultureInfo.InvariantCulture);
                string name = baseName + "_" + suffix.ToString(System.Globalization.CultureInfo.InvariantCulture);
                if (!usedIds.Contains(id) && !usedNames.Contains(name)) {
                    usedIds.Add(id);
                    usedNames.Add(name);
                    return (id, name);
                }
            }
        }

        private static Dictionary<string, OfficeXmlNode> IndexStylesById(OfficeXmlNode styles) {
            var index = new Dictionary<string, OfficeXmlNode>(StringComparer.Ordinal);
            foreach (OfficeXmlNode style in styles.WElements("style")) {
                string? id = style.WAttr("styleId");
                if (!string.IsNullOrEmpty(id) && !index.ContainsKey(id!)) {
                    index.Add(id!, style);
                }
            }

            return index;
        }

        private static string? GetStyleNameKey(OfficeXmlNode style) {
            string? name = style.WChild("name").WVal();
            if (string.IsNullOrWhiteSpace(name)) {
                return null;
            }

            return (style.WAttr("type") ?? string.Empty) + "|" + name!.Trim();
        }

        private static string CanonicalizeStyle(OfficeXmlNode style) {
            var builder = new StringBuilder();
            builder.Append(style.WAttr("type"));
            foreach (OfficeXmlNode child in style.Children()) {
                if (!PresentationStyleChildren.Contains(child.LocalName)) AppendCanonical(builder, child, ignoreNumberingIds: true);
            }
            return builder.ToString();
        }

        private static string Canonicalize(OfficeXmlNode element) {
            if (element.IsNone) return string.Empty;
            var builder = new StringBuilder();
            AppendCanonical(builder, element, ignoreNumberingIds: false);
            return builder.ToString();
        }

        private static void AppendCanonical(StringBuilder builder, OfficeXmlNode element, bool ignoreNumberingIds, int depth = 0) {
            if (element.LocalName == "extLst" || ignoreNumberingIds && element.Is(W, "numId")) return;
            if (depth >= MaximumMergeStyleDepth)
                throw new InvalidDataException($"Word style markup exceeds the supported limit of {MaximumMergeStyleDepth} levels.");
            builder.Append('<').Append(element.NamespaceUri).Append(':').Append(element.LocalName);
            foreach (WordXmlAttribute attribute in WordXmlNodes.Attributes(element)
                .OrderBy(attribute => attribute.NamespaceUri, StringComparer.Ordinal)
                .ThenBy(attribute => attribute.LocalName, StringComparer.Ordinal)) {
                builder.Append(' ').Append(attribute.NamespaceUri).Append(':').Append(attribute.LocalName)
                    .Append("=\"").Append(attribute.Value).Append('"');
            }
            builder.Append('>');
            if (element.FirstChild.IsNone) builder.Append(element.InnerText);
            else foreach (OfficeXmlNode child in element.Children()) AppendCanonical(builder, child, ignoreNumberingIds, depth + 1);
            builder.Append("</>");
        }
    }
}
