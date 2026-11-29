using System.Globalization;
using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

/// <summary>Decides what happens when an imported style matches a style the target document already has.</summary>
/// <remarks>A style matches when it has the same type and name, or the same type and identifier.</remarks>
public enum WordStyleConflictMode {
    /// <summary>Keep the target's style. Imported styles that refer to it use the target's definition.</summary>
    KeepTarget,
    /// <summary>Replace the target's definition with the imported one, keeping the target's identifier.</summary>
    Overwrite,
    /// <summary>Import the style alongside the target's under a new, unique identifier and name.</summary>
    Rename
}

/// <summary>What <see cref="WordStyleCollection.Import(WordDocument, WordStyleConflictMode, IEnumerable{string}?)"/> did with each style.</summary>
public sealed class WordStyleImportReport {
    internal WordStyleImportReport(IReadOnlyList<string> added, IReadOnlyList<string> replaced, IReadOnlyList<string> kept,
        IReadOnlyDictionary<string, string> renamed) {
        Added = added;
        Replaced = replaced;
        Kept = kept;
        Renamed = renamed;
    }

    /// <summary>Gets the identifiers of styles added under their source identifier.</summary>
    public IReadOnlyList<string> Added { get; }

    /// <summary>Gets the identifiers of target styles whose definitions were replaced.</summary>
    public IReadOnlyList<string> Replaced { get; }

    /// <summary>Gets the identifiers of target styles kept in place of a matching imported style.</summary>
    public IReadOnlyList<string> Kept { get; }

    /// <summary>Gets each source identifier that was imported under a new identifier, mapped to that identifier.</summary>
    public IReadOnlyDictionary<string, string> Renamed { get; }
}

public sealed partial class WordStyleCollection {
    /// <summary>
    /// Copies styles from another document, together with the styles they are based on, link to or are followed by,
    /// and the lists they number paragraphs with.
    /// </summary>
    /// <param name="source">The document or template to copy from. It is not changed; a read-only load is enough.</param>
    /// <param name="conflictMode">
    /// What to do when the target already has a style matching a requested style. Styles copied only because a
    /// requested style depends on them use the target's matching style when there is one.
    /// </param>
    /// <param name="styleIds">Identifiers of the styles to copy; <see langword="null"/> copies every style.</param>
    /// <returns>Which styles were added, replaced, kept or renamed.</returns>
    /// <remarks>
    /// A target style that matches only by identifier but has a different type is never overwritten or kept; the
    /// imported style is renamed. Document defaults and the document theme are not copied.
    /// </remarks>
    /// <exception cref="KeyNotFoundException">A requested identifier does not exist in <paramref name="source"/>.</exception>
    public WordStyleImportReport Import(WordDocument source, WordStyleConflictMode conflictMode = WordStyleConflictMode.KeepTarget,
        IEnumerable<string>? styleIds = null) {
        ArgumentNullException.ThrowIfNull(source);
        if (ReferenceEquals(source, _document)) throw new ArgumentException("A document cannot import its own styles.", nameof(source));
        if (_document.FileOpenAccess == FileAccess.Read) throw new InvalidOperationException("A read-only document's styles cannot be changed.");
        string[]? requested = styleIds?.ToArray();
        OfficeXmlNode targetStyles = _document.GetStyleDefinitionsRoot(create: true);
        OfficeXmlNode sourceStyles = source.GetStyleDefinitionsRoot();
        var plan = new ImportPlan(sourceStyles, targetStyles, conflictMode);
        if (sourceStyles.Exists) {
            plan.Select(requested);
            plan.Commit(source, _document);
            _document.InvalidateBuiltInStyleIndex();
            _document._ownedModel?.InvalidateOwnedStyles();
            _document._ownedModel?.MarkChanged();
        } else if (requested is { Length: > 0 }) {
            throw new KeyNotFoundException("The source document defines no styles.");
        }
        return plan.CreateReport();
    }

    private sealed class ImportPlan {
        private const int W = WordXml.W;
        private static readonly OfficeXmlChildOrder StyleOrder = WordXml.ChildOrder(W, "name", "aliases", "basedOn", "next", "link", "autoRedefine",
            "hidden", "uiPriority", "semiHidden", "unhideWhenUsed", "qFormat", "locked", "personal", "personalCompose", "personalReply", "rsid",
            "pPr", "rPr", "tblPr", "trPr", "tcPr", "tblStylePr");
        private static readonly OfficeXmlChildOrder StylesOrder = WordXml.ChildOrder(W, "docDefaults", "latentStyles", "style");
        private readonly OfficeXmlNode _source;
        private readonly OfficeXmlNode _target;
        private readonly WordStyleConflictMode _mode;
        private readonly Dictionary<string, OfficeXmlNode> _sourceById = new(StringComparer.Ordinal);
        private readonly Dictionary<string, string> _map = new(StringComparer.Ordinal);
        private readonly List<(OfficeXmlNode Source, string Id, string? Name, OfficeXmlNode Replaces)> _copies = new();
        private readonly List<string> _added = new(), _replaced = new(), _kept = new();
        private readonly Dictionary<string, string> _renamed = new(StringComparer.Ordinal);
        private readonly Dictionary<int, int> _numberingMap = new();

        internal ImportPlan(OfficeXmlNode source, OfficeXmlNode target, WordStyleConflictMode mode) {
            _source = source;
            _target = target;
            _mode = mode;
            foreach (OfficeXmlNode style in source.Children(W, "style")) {
                if (style.WAttr("styleId") is { Length: > 0 } id && !_sourceById.ContainsKey(id)) _sourceById.Add(id, style);
            }
        }

        internal void Select(IEnumerable<string>? requested) {
            var selected = new HashSet<string>(StringComparer.Ordinal);
            var explicitlyRequested = new HashSet<string>(StringComparer.Ordinal);
            var pending = new Queue<string>();
            void Include(string id) {
                if (selected.Add(id)) pending.Enqueue(id);
            }

            if (requested == null) {
                foreach (string id in _sourceById.Keys) Include(id);
            } else {
                foreach (string id in requested) {
                    if (!_sourceById.ContainsKey(id)) throw new KeyNotFoundException($"The source document defines no style with the identifier '{id}'.");
                    explicitlyRequested.Add(id);
                    Include(id);
                }
            }
            while (pending.Count > 0) {
                OfficeXmlNode style = _sourceById[pending.Dequeue()];
                foreach (string name in ReferenceNames) {
                    string? related = style.WChild(name).WVal();
                    if (!string.IsNullOrEmpty(related) && _sourceById.ContainsKey(related!)) Include(related!);
                }
            }

            // Selected source styles keep their identifiers when added, so a renamed copy must not take one of them.
            var targetIds = new HashSet<string>(selected, StringComparer.Ordinal);
            var targetNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (OfficeXmlNode style in _target.Children(W, "style")) {
                if (style.WAttr("styleId") is { } id) targetIds.Add(id);
                if (StyleName(style) is { } name) targetNames.Add(name);
            }

            foreach (OfficeXmlNode style in _source.Children(W, "style")) {
                string id = style.WAttr("styleId") ?? string.Empty;
                if (!selected.Contains(id) || _map.ContainsKey(id)) continue;
                OfficeXmlNode match = FindMatch(style, out bool typeClash);
                // Styles pulled in only as dependencies use the target's matching definition.
                WordStyleConflictMode mode = requested == null || explicitlyRequested.Contains(id) ? _mode : WordStyleConflictMode.KeepTarget;
                string? sourceName = StyleName(style);
                if (match.IsNone && sourceName != null && targetNames.Contains(sourceName)) typeClash = true;
                if (match.IsNone && !typeClash) {
                    _map[id] = id;
                    targetIds.Add(id);
                    if (sourceName != null) targetNames.Add(sourceName);
                    _copies.Add((style, id, null, default));
                    _added.Add(id);
                } else if (match.Exists && mode == WordStyleConflictMode.KeepTarget) {
                    string matchId = match.WAttr("styleId")!;
                    _map[id] = matchId;
                    _kept.Add(matchId);
                } else if (match.Exists && mode == WordStyleConflictMode.Overwrite) {
                    string matchId = match.WAttr("styleId")!;
                    _map[id] = matchId;
                    _copies.Add((style, matchId, null, match));
                    _replaced.Add(matchId);
                } else {
                    (string newId, string newName) = CreateUniqueIdentity(id, sourceName ?? id, targetIds, targetNames);
                    _map[id] = newId;
                    _copies.Add((style, newId, newName, default));
                    _renamed.Add(id, newId);
                }
            }
        }

        private static readonly string[] ReferenceNames = { "basedOn", "link", "next" };

        private static string? StyleName(OfficeXmlNode style) => style.WChild("name").WVal()?.Trim();

        private OfficeXmlNode FindMatch(OfficeXmlNode source, out bool typeClash) {
            string? type = source.WAttr("type");
            string? id = source.WAttr("styleId");
            string? name = StyleName(source);
            OfficeXmlNode byId = default;
            foreach (OfficeXmlNode candidate in _target.Children(W, "style")) {
                if (name != null && candidate.WAttr("type") == type && string.Equals(StyleName(candidate), name, StringComparison.OrdinalIgnoreCase)) {
                    typeClash = false;
                    return candidate;
                }
                if (byId.IsNone && candidate.WAttr("styleId") == id) byId = candidate;
            }
            typeClash = byId.Exists && byId.WAttr("type") != type;
            return typeClash ? default : byId;
        }

        private static (string Id, string Name) CreateUniqueIdentity(string baseId, string baseName, HashSet<string> ids, HashSet<string> names) {
            for (int suffix = 1; ; suffix++) {
                string digits = suffix.ToString(CultureInfo.InvariantCulture);
                string id = baseId + "_" + digits;
                string name = baseName + " " + digits;
                if (ids.Contains(id) || names.Contains(name)) continue;
                ids.Add(id);
                names.Add(name);
                return (id, name);
            }
        }

        internal void Commit(WordDocument source, WordDocument destination) {
            ImportNumbering(source, destination);
            foreach ((OfficeXmlNode style, string id, string? name, OfficeXmlNode replaces) in _copies) {
                OfficeXmlNode copy = style.Clone();
                copy.SetAttribute(W, "styleId", id);
                if (name != null) {
                    copy.GetOrAddChild(W, "name", StyleOrder).SetAttribute(W, "val", name);
                    copy.SetAttribute(W, "customStyle", "true");
                }
                foreach (string reference in ReferenceNames) RemapStyleReference(copy.WChild(reference));
                foreach (OfficeXmlNode numbering in copy.ContentDescendants(W, "numId")) {
                    if (ReadInt(numbering, "val") is int numberId && _numberingMap.TryGetValue(numberId, out int mapped)) {
                        SetInt(numbering, "val", mapped);
                    }
                }

                // The target decides which definition is default.
                copy.SetAttribute(W, "default", replaces.WAttr("default"));
                if (replaces.Exists) {
                    _target.InsertBefore(copy, replaces);
                    replaces.Remove();
                } else {
                    _target.InsertOrdered(copy, StylesOrder);
                }
            }
            MergeCompatibilityDeclarations(_source, _target);
        }

        private void RemapStyleReference(OfficeXmlNode reference) {
            if (reference.WVal() is { } id && _map.TryGetValue(id, out string? mapped)) reference.SetAttribute(W, "val", mapped);
        }

        /// <summary>Copies the list definitions referenced by the imported styles.</summary>
        private void ImportNumbering(WordDocument source, WordDocument destination) {
            OfficeXmlNode numbering = source.GetStyleNumberingRoot(create: false);
            if (numbering.IsNone) return;
            var used = new HashSet<int>();
            foreach (var copy in _copies) {
                foreach (OfficeXmlNode id in copy.Source.ContentDescendants(W, "numId")) {
                    if (ReadInt(id, "val") is int numberId && numberId > 0) used.Add(numberId);
                }
            }
            if (used.Count == 0) return;

            OfficeXmlNode target = destination.GetStyleNumberingRoot(create: true);
            int nextAbstract = NextId(target, "abstractNum", "abstractNumId", -1);
            int nextNumber = NextId(target, "num", "numId", 0);
            var abstractMap = new Dictionary<int, int>();

            foreach (OfficeXmlNode number in numbering.Children(W, "num")) {
                if (ReadInt(number, "numId") is not int numberId || !used.Contains(numberId)) continue;
                int? sourceAbstract = ReadInt(number.WChild("abstractNumId"), "val");
                if (sourceAbstract is int abstractId && !abstractMap.ContainsKey(abstractId)) {
                    foreach (OfficeXmlNode definition in numbering.Children(W, "abstractNum")) {
                        if (ReadInt(definition, "abstractNumId") != abstractId) continue;
                        OfficeXmlNode copy = definition.Clone();
                        SetInt(copy, "abstractNumId", nextAbstract);
                        abstractMap.Add(abstractId, nextAbstract++);
                        // Picture bullets live in the source package. The text bullet remains available.
                        foreach (OfficeXmlNode picture in copy.ContentDescendants(W, "lvlPicBulletId")) picture.Remove();
                        foreach (OfficeXmlNode style in copy.ContentDescendants(W, "pStyle")) RemapStyleReference(style);
                        target.InsertOrdered(copy, WNumberingView.Order);
                        break;
                    }
                }

                OfficeXmlNode instance = number.Clone();
                SetInt(instance, "numId", nextNumber);
                _numberingMap[numberId] = nextNumber++;
                if (sourceAbstract is int original && abstractMap.TryGetValue(original, out int mapped)) {
                    SetInt(instance.WChild("abstractNumId"), "val", mapped);
                }
                target.InsertOrdered(instance, WNumberingView.Order);
            }
            MergeCompatibilityDeclarations(numbering, target);
        }

        private static int NextId(OfficeXmlNode root, string child, string name, int minimum) {
            int maximum = minimum;
            foreach (OfficeXmlNode node in root.Children(W, child)) {
                if (ReadInt(node, name) is int id && id > maximum) maximum = id;
            }
            return checked(maximum + 1);
        }

        private static int? ReadInt(OfficeXmlNode node, string name) =>
            int.TryParse(node.WAttr(name), NumberStyles.Integer, CultureInfo.InvariantCulture, out int value) ? value : null;

        private static void SetInt(OfficeXmlNode node, string name, int value) =>
            node.SetAttribute(W, name, value.ToString(CultureInfo.InvariantCulture));

        private static void MergeCompatibilityDeclarations(OfficeXmlNode source, OfficeXmlNode target) {
            const int Mc = OfficeXmlNamespaces.MarkupCompatibility;
            Dictionary<string, string> declared = ReadRootNamespaces(target);
            foreach (KeyValuePair<string, string> declaration in ReadRootNamespaces(source)) {
                if (declared.ContainsKey(declaration.Key)) continue;
                declared.Add(declaration.Key, declaration.Value);
                target.DeclareNamespace(declaration.Key, declaration.Value);
            }

            string? from = source.Attribute(Mc, "Ignorable");
            if (string.IsNullOrWhiteSpace(from)) return;
            var prefixes = new List<string>((target.Attribute(Mc, "Ignorable") ?? string.Empty)
                .Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries));
            bool changed = false;
            foreach (string prefix in from!.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries)) {
                if (prefixes.Contains(prefix) || !declared.ContainsKey(prefix)) continue;
                prefixes.Add(prefix);
                changed = true;
            }
            if (changed) target.SetAttribute(Mc, "Ignorable", string.Join(" ", prefixes));
        }

        private static Dictionary<string, string> ReadRootNamespaces(OfficeXmlNode root) {
            var declarations = new Dictionary<string, string>(StringComparer.Ordinal);
            using var xml = new MemoryStream(root.OuterXml(), writable: false);
            using XmlReader reader = XmlReader.Create(xml, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null });
            reader.MoveToContent();
            while (reader.MoveToNextAttribute()) {
                if (reader.Prefix == "xmlns") declarations[reader.LocalName] = reader.Value;
                else if (reader.Name == "xmlns") declarations[string.Empty] = reader.Value;
            }
            return declarations;
        }

        internal WordStyleImportReport CreateReport() => new(_added, _replaced, _kept, _renamed);
    }
}
