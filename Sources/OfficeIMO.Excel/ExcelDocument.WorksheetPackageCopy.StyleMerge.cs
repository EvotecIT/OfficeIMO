using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenXml.Internal;
using System.Globalization;
using System.Text;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private const int StyleNamespace = OfficeXmlNamespaces.SpreadsheetML;
        private const uint FirstCustomNumberFormatId = 164U;

        private static readonly string[] BorderSideNames = { "left", "right", "top", "bottom", "diagonal", "vertical", "horizontal", "start", "end" };

        // The attributes a cell format key reads through the target's indexes rather than as text.
        private static readonly string[] CellFormatReferenceAttributes = { "numFmtId", "fontId", "fillId", "borderId", "xfId" };

        // The attributes and parts that say which properties a cell format has of its own, and what holds each property.
        private static readonly (string Apply, string Property)[] CellFormatProperties = {
            ("applyNumberFormat", "numFmtId"), ("applyFont", "fontId"), ("applyFill", "fillId"), ("applyBorder", "borderId"),
            ("applyAlignment", "alignment"), ("applyProtection", "protection")
        };

        /// <summary>
        /// Merges a source workbook's styles into the target workbook for one worksheet copy. Each source entry maps to the
        /// first target entry with the same properties and color binding, and is appended only when the target has none, so copying more sheets
        /// from the same source, or from a source with the same styles, adds nothing. A theme or palette reference has the
        /// same binding as the same reference in the target when both workbooks resolve it to the same color. The target is
        /// indexed afresh for every copy, so changes to either stylesheet between copies are always seen, and entries are
        /// visited in index order, so equal inputs give equal output.
        /// </summary>
        private sealed class StylesheetMerger {
            private readonly OfficeXmlNode _source;
            private readonly ExcelStylesheet _target;
            private readonly WorkbookStyleColorResolver _sourceColors;
            private readonly WorkbookStyleColorResolver _targetColors;
            private readonly NumberFormatRegistry _numberFormats;

            internal StylesheetMerger(OfficeXmlNode source, ExcelStylesheet target,
                WorkbookStyleColorResolver sourceColors, WorkbookStyleColorResolver targetColors) {
                _source = source;
                _target = target;
                _sourceColors = sourceColors;
                _targetColors = targetColors;
                _numberFormats = NumberFormatRegistry.Create(target);
            }

            internal WorksheetStyleCopyMap Merge() {
                Dictionary<uint, uint> numberFormatMap = MergeNumberingFormats();
                var (fonts, fontMap) = MergeEntries("fonts", "font");
                var (fills, fillMap) = MergeEntries("fills", "fill");
                var (borders, borderMap) = MergeEntries("borders", "border");

                var references = new CellFormatReferences(_numberFormats, numberFormatMap, fonts, fontMap, fills, fillMap, borders, borderMap);
                Dictionary<uint, uint> cellFormatMap = MergeCellFormats(references);
                var (_, differentialFormatMap) = MergeEntries("dxfs", "dxf", RemapDifferentialNumberFormats);
                return new WorksheetStyleCopyMap(cellFormatMap, differentialFormatMap);
            }

            private Dictionary<uint, uint> MergeNumberingFormats() {
                var map = new Dictionary<uint, uint>();
                foreach (OfficeXmlNode format in CopyStyleEntries(_source, "numFmts", "numFmt")) {
                    if (format.UInt32Attribute("numFmtId") is uint id && id >= FirstCustomNumberFormatId
                        && format.Attribute("formatCode") is string code) {
                        map[id] = _numberFormats.GetOrList(format, code);
                    }
                }
                return map;
            }

            private void RemapDifferentialNumberFormats(OfficeXmlNode differentialFormat) {
                foreach (OfficeXmlNode format in ExcelStylesheet.StyleChildren(differentialFormat, "numFmt")) {
                    if (format.UInt32Attribute("numFmtId") is uint id && id >= FirstCustomNumberFormatId
                        && format.Attribute("formatCode") is string code) {
                        format.SetUInt32Attribute("numFmtId", _numberFormats.GetOrReserve(code));
                    }
                }
            }

            /// <summary>
            /// Indexes target fonts, fills, borders and dxfs by their stored properties. A theme or palette reference must
            /// not alias a fixed RGB color: later theme or palette edits change only the referenced color.
            /// </summary>
            private static StyleEntryIndex IndexEntries(OfficeXmlNode target, string name) {
                var index = new StyleEntryIndex();
                foreach (OfficeXmlNode entry in ExcelStylesheet.StyleChildren(target, name)) {
                    string key = BuildEntryKey(entry);
                    if (name == "fill" && index.Count < 2U && !IsReservedFillKey(index.Count, key)) {
                        // Excel draws the first two fills as none and gray125 whatever they hold.
                        index.AddUnmatched();
                        continue;
                    }

                    index.Add(key);
                }

                return index;
            }

            private (StyleEntryIndex Index, Dictionary<uint, uint> Map) MergeEntries(
                string collection, string name, Action<OfficeXmlNode>? prepare = null) {
                OfficeXmlNode target = ExcelStylesheet.StyleCollection(_target.Root, collection);
                StyleEntryIndex targetIndex = IndexEntries(target, name);
                var map = new Dictionary<uint, uint>();
                uint sourceIndex = 0;
                foreach (OfficeXmlNode entry in CopyStyleEntries(_source, collection, name)) {
                    OfficeXmlNode copied = CopyStyleEntry(entry, target);
                    prepare?.Invoke(copied);
                    if (name == "fill" && sourceIndex < 2U && targetIndex.Count >= 2U && IsReservedFillKey(sourceIndex, BuildEntryKey(copied))) {
                        map[sourceIndex] = sourceIndex++;
                        continue;
                    }

                    // An appended entry uses fixed colors. A target entry may keep references that resolve alike.
                    string? boundKey = _sourceColors.StyleKeyKeepingReferencesResolvedAlike(copied, _targetColors);
                    _sourceColors.NormalizeStyleColors(copied);
                    map[sourceIndex++] = AppendOrReuse(target, targetIndex, entry, copied, BuildEntryKey(copied), boundKey);
                }

                return (targetIndex, map);
            }

            private Dictionary<uint, uint> MergeCellFormats(CellFormatReferences references) {
                OfficeXmlNode target = ExcelStylesheet.StyleCollection(_target.Root, "cellXfs");
                var index = new StyleEntryIndex();
                foreach (OfficeXmlNode format in ExcelStylesheet.StyleChildren(target, "xf")) {
                    index.Add(references.BuildKey(format));
                }

                var styles = new NamedStyleMerger(_source, _target.Root, references);
                var map = new Dictionary<uint, uint>();
                uint sourceIndex = 0;
                foreach (OfficeXmlNode format in CopyStyleEntries(_source, "cellXfs", "xf")) {
                    OfficeXmlNode copied = CopyStyleEntry(format, target);
                    references.Remap(copied);
                    styles.Bind(copied);
                    map[sourceIndex++] = AppendOrReuse(target, index, format, copied, references.BuildKey(copied));
                }

                return map;
            }

            /// <summary>Returns the first target entry with either key, or appends the prepared entry.</summary>
            private static uint AppendOrReuse(OfficeXmlNode target, StyleEntryIndex index, OfficeXmlNode source, OfficeXmlNode entry, string key, string? boundKey = null) {
                bool found = index.TryFind(key, out uint existing);
                if (boundKey != null && index.TryFind(boundKey, out uint bound) && (!found || bound < existing)) {
                    existing = bound;
                    found = true;
                }

                if (found) {
                    return existing;
                }

                AppendStyleEntry(target, source, entry, index.Count + 1U);
                return index.Add(key);
            }

            private static bool IsReservedFillKey(uint position, string key) =>
                string.Equals(key, position == 0U ? StyleMergeKeys.NoneFill : StyleMergeKeys.Gray125Fill, StringComparison.Ordinal);
        }

        /// <summary>
        /// Maps a copied cell format's number format, font, fill and border onto the target, and keys cell formats by the
        /// first target entry each of those references renders as.
        /// </summary>
        private sealed class CellFormatReferences {
            private readonly NumberFormatRegistry _numberFormats;
            private readonly IReadOnlyDictionary<uint, uint> _numberFormatMap;
            private readonly StyleEntryIndex _fonts;
            private readonly IReadOnlyDictionary<uint, uint> _fontMap;
            private readonly StyleEntryIndex _fills;
            private readonly IReadOnlyDictionary<uint, uint> _fillMap;
            private readonly StyleEntryIndex _borders;
            private readonly IReadOnlyDictionary<uint, uint> _borderMap;

            internal CellFormatReferences(
                NumberFormatRegistry numberFormats,
                IReadOnlyDictionary<uint, uint> numberFormatMap,
                StyleEntryIndex fonts,
                IReadOnlyDictionary<uint, uint> fontMap,
                StyleEntryIndex fills,
                IReadOnlyDictionary<uint, uint> fillMap,
                StyleEntryIndex borders,
                IReadOnlyDictionary<uint, uint> borderMap) {
                _numberFormats = numberFormats;
                _numberFormatMap = numberFormatMap;
                _fonts = fonts;
                _fontMap = fontMap;
                _fills = fills;
                _fillMap = fillMap;
                _borders = borders;
                _borderMap = borderMap;
            }

            internal void Remap(OfficeXmlNode format) {
                RemapStyleReference(format, "numFmtId", _numberFormatMap);
                RemapStyleReference(format, "fontId", _fontMap);
                RemapStyleReference(format, "fillId", _fillMap);
                RemapStyleReference(format, "borderId", _borderMap);
            }

            /// <summary>
            /// Builds a key that is equal for two cell formats with the same cell style and the same referenced style identities.
            /// </summary>
            internal string BuildKey(OfficeXmlNode format) {
                var builder = new StringBuilder();
                AppendReference(builder, format.Attribute("numFmtId"), _numberFormats.Canonical);
                AppendReference(builder, format.Attribute("fontId"), _fonts.Canonical);
                AppendReference(builder, format.Attribute("fillId"), _fills.Canonical);
                AppendReference(builder, format.Attribute("borderId"), _borders.Canonical);
                AppendReference(builder, format.Attribute("xfId"), static id => id);
                AppendStyleKey(builder, format, IsDefaultFormatPart, cellFormat: true);
                return builder.ToString();
            }

            /// <summary>Identifies one property of a format whose references point at the target.</summary>
            internal string PropertyKey(OfficeXmlNode format, string property) {
                var builder = new StringBuilder();
                switch (property) {
                    case "numFmtId": AppendReference(builder, format.Attribute(property), _numberFormats.Canonical); break;
                    case "fontId": AppendReference(builder, format.Attribute(property), _fonts.Canonical); break;
                    case "fillId": AppendReference(builder, format.Attribute(property), _fills.Canonical); break;
                    case "borderId": AppendReference(builder, format.Attribute(property), _borders.Canonical); break;
                    default:
                        OfficeXmlNode part = ExcelStylesheet.StyleCollection(format, property);
                        if (part.Exists && !IsDefaultFormatPart(part)) AppendStyleKey(builder, part);
                        break;
                }
                return builder.ToString();
            }

            private static void AppendReference(StringBuilder builder, string? value, Func<uint, uint> canonical) {
                if (value == null) {
                    builder.Append(canonical(0U).ToString(CultureInfo.InvariantCulture));
                } else if (OfficeXmlViewValues.ParseUInt32(value) is uint id) {
                    builder.Append(canonical(id).ToString(CultureInfo.InvariantCulture));
                } else {
                    // Keep an unreadable reference distinct from a numeric one.
                    AppendKeyText(builder.Append('?'), value);
                }

                builder.Append(';');
            }
        }

        /// <summary>
        /// Gives copied cell formats a named cell style of the target as their parent. Excel ignores a style format without a
        /// name, and takes properties a cell shares with its parent as the style's, which a table style then draws over.
        /// </summary>
        private sealed class NamedStyleMerger {
            private readonly CellFormatReferences _references;
            private readonly OfficeXmlNode _targetFormats;
            private readonly OfficeXmlNode _targetStyles;
            private readonly List<OfficeXmlNode> _sourceFormats;
            private readonly Dictionary<uint, OfficeXmlNode> _sourceStyles = new Dictionary<uint, OfficeXmlNode>();
            private readonly List<OfficeXmlNode> _formats;
            private readonly List<OfficeXmlNode> _styles;
            private readonly uint _normal;
            private readonly Dictionary<uint, (uint Id, HashSet<string> Changed, Dictionary<string, string> Keys)> _parents = new();

            internal NamedStyleMerger(OfficeXmlNode source, OfficeXmlNode target, CellFormatReferences references) {
                _references = references;
                _targetFormats = ExcelStylesheet.StyleCollection(target, "cellStyleXfs");
                _targetStyles = ExcelStylesheet.StyleCollection(target, "cellStyles");
                _sourceFormats = CopyStyleEntries(source, "cellStyleXfs", "xf").ToList();
                foreach (OfficeXmlNode style in CopyStyleEntries(source, "cellStyles", "cellStyle")) {
                    uint id = style.UInt32Attribute("xfId") ?? 0U;
                    if (!_sourceStyles.ContainsKey(id)) _sourceStyles.Add(id, style);
                }
                _formats = ExcelStylesheet.StyleChildren(_targetFormats, "xf").ToList();
                _styles = ExcelStylesheet.StyleChildren(_targetStyles, "cellStyle").ToList();
                OfficeXmlNode normal = _styles.FirstOrDefault(IsNormal);
                _normal = normal.Exists ? normal.UInt32Attribute("xfId") ?? 0U : 0U;
            }

            /// <summary>Points a copied format at its style in the target, and marks what differs from that style as the cell's own.</summary>
            internal void Bind(OfficeXmlNode format) {
                uint sourceId = format.UInt32Attribute("xfId") ?? 0U;
                if (!_parents.TryGetValue(sourceId, out var parent)) _parents.Add(sourceId, parent = Resolve(sourceId));
                format.SetUInt32Attribute("xfId", parent.Id);
                foreach (var (apply, property) in CellFormatProperties) {
                    if (parent.Changed.Contains(property) && _references.PropertyKey(format, property) != parent.Keys[property]) {
                        format.SetBooleanAttribute(apply, true);
                    }
                }
            }

            private (uint Id, HashSet<string> Changed, Dictionary<string, string> Keys) Resolve(uint sourceId) {
                OfficeXmlNode sourceFormat = sourceId < _sourceFormats.Count ? _sourceFormats[(int)sourceId] : default;
                OfficeXmlNode copied = default;
                if (sourceFormat.Exists) {
                    copied = CopyStyleEntry(sourceFormat, _targetFormats);
                    _references.Remap(copied);
                }

                uint id = _normal;
                if (copied.Exists && _sourceStyles.TryGetValue(sourceId, out OfficeXmlNode style) && !IsNormal(style)) {
                    OfficeXmlNode existing = _styles.FirstOrDefault(item => SameStyle(item, style));
                    id = existing.Exists ? existing.UInt32Attribute("xfId") ?? 0U : Append(style, sourceFormat, copied);
                }

                OfficeXmlNode target = id < _formats.Count ? _formats[(int)id] : default;
                var keys = CellFormatProperties.ToDictionary(static item => item.Property, item => _references.PropertyKey(target, item.Property));
                var changed = new HashSet<string>(CellFormatProperties.Select(static item => item.Property)
                    .Where(property => copied.IsNone || _references.PropertyKey(copied, property) != keys[property]), StringComparer.Ordinal);
                return (id, changed, keys);
            }

            private uint Append(OfficeXmlNode style, OfficeXmlNode sourceFormat, OfficeXmlNode format) {
                uint id = (uint)_formats.Count;
                AppendStyleEntry(_targetFormats, sourceFormat, format, id + 1U);
                _formats.Add(format);
                OfficeXmlNode copied = CopyStyleEntry(style, _targetStyles);
                copied.SetUInt32Attribute("xfId", id);
                AppendStyleEntry(_targetStyles, style, copied, (uint)_styles.Count + 1U);
                _styles.Add(copied);
                return id;
            }

            private static bool IsNormal(OfficeXmlNode style) => style.UInt32Attribute("builtinId") == 0U
                || !style.HasAttribute("builtinId") && string.Equals(style.Attribute("name"), "Normal", StringComparison.OrdinalIgnoreCase);

            // Built-in styles have translated names. The row and column outline styles share an id and differ by level.
            private static bool SameStyle(OfficeXmlNode left, OfficeXmlNode right) =>
                left.UInt32Attribute("builtinId") is uint id && id == right.UInt32Attribute("builtinId")
                    && (left.UInt32Attribute("iLevel") ?? 0U) == (right.UInt32Attribute("iLevel") ?? 0U)
                || string.Equals(left.Attribute("name"), right.Attribute("name"), StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>
        /// Finds the first target style entry with a given key. Each target entry also records the first identical earlier
        /// entry, so cell formats can compare equivalent references without losing their color bindings.
        /// </summary>
        private sealed class StyleEntryIndex {
            private readonly Dictionary<string, uint> _firstIndexes = new Dictionary<string, uint>(StringComparer.Ordinal);
            private readonly List<uint> _canonicalIndexes = new List<uint>();

            internal uint Count => (uint)_canonicalIndexes.Count;

            /// <summary>Records the next entry and returns the index of the first entry with the same key.</summary>
            internal uint Add(string key) {
                uint canonical = Count;
                if (_firstIndexes.TryGetValue(key, out uint first)) {
                    canonical = Math.Min(canonical, first);
                }

                AddFirst(key, canonical);

                _canonicalIndexes.Add(canonical);
                return canonical;
            }

            /// <summary>Records the next entry as one no copied entry may reuse.</summary>
            internal void AddUnmatched() => _canonicalIndexes.Add(Count);

            internal bool TryFind(string key, out uint index) => _firstIndexes.TryGetValue(key, out index);

            internal uint Canonical(uint index) {
                if (index < Count) {
                    return _canonicalIndexes[(int)index];
                }

                return index;
            }

            private void AddFirst(string key, uint index) {
                if (!_firstIndexes.ContainsKey(key)) {
                    _firstIndexes.Add(key, index);
                }
            }
        }

        /// <summary>
        /// Keeps each custom number format id naming one format code across the target's numFmts and dxfs. Excel reads both
        /// into one table, so a copied format must neither take an id the target uses for another code nor add a second id
        /// for a code the target already has.
        /// </summary>
        private sealed class NumberFormatRegistry {
            private readonly ExcelStylesheet _stylesheet;
            private uint _listedEntryCount;
            private readonly Dictionary<string, uint> _idsByCode = new Dictionary<string, uint>(StringComparer.Ordinal);
            private readonly Dictionary<uint, string> _codesById = new Dictionary<uint, string>();
            private readonly Dictionary<uint, uint> _canonicalIds = new Dictionary<uint, uint>();
            private readonly HashSet<string> _listedCodes = new HashSet<string>(StringComparer.Ordinal);
            private uint _nextId = FirstCustomNumberFormatId;

            private NumberFormatRegistry(ExcelStylesheet stylesheet) {
                _stylesheet = stylesheet;
            }

            internal static NumberFormatRegistry Create(ExcelStylesheet stylesheet) {
                var registry = new NumberFormatRegistry(stylesheet);
                foreach (OfficeXmlNode format in CopyStyleEntries(stylesheet.Root, "numFmts", "numFmt")) {
                    registry._listedEntryCount++;
                    registry.Register(format, listed: true);
                }

                foreach (OfficeXmlNode differential in CopyStyleEntries(stylesheet.Root, "dxfs", "dxf")) {
                    foreach (OfficeXmlNode format in ExcelStylesheet.StyleChildren(differential, "numFmt")) {
                        registry.Register(format, listed: false);
                    }
                }

                return registry;
            }

            /// <summary>Maps a target id to the first id the target uses for the same code.</summary>
            internal uint Canonical(uint id) {
                if (_canonicalIds.TryGetValue(id, out uint canonical)) {
                    return canonical;
                }

                return id;
            }

            /// <summary>Returns the target id for a source numFmts entry, and lists a copy of it when the target does not list its code.</summary>
            internal uint GetOrList(OfficeXmlNode sourceFormat, string code) {
                uint id = GetOrReserve(code);
                if (_listedCodes.Add(code)) {
                    OfficeXmlNode formats = _stylesheet.GetOrAddCollection("numFmts");
                    OfficeXmlNode copied = CopyStyleEntry(sourceFormat, formats);
                    copied.SetUInt32Attribute("numFmtId", id);
                    AppendStyleEntry(formats, sourceFormat, copied, ++_listedEntryCount);
                }

                return id;
            }

            /// <summary>Returns the target id for a code, reserving an unused id when the target has no format with that code.</summary>
            internal uint GetOrReserve(string code) {
                if (_idsByCode.TryGetValue(code, out uint id)) {
                    return id;
                }

                id = _nextId;
                _nextId = checked(_nextId + 1U);
                _idsByCode.Add(code, id);
                _codesById.Add(id, code);
                _canonicalIds.Add(id, id);
                return id;
            }

            private void Register(OfficeXmlNode format, bool listed) {
                uint? id = format.UInt32Attribute("numFmtId");
                string? code = format.Attribute("formatCode");
                if (!id.HasValue || id.Value < FirstCustomNumberFormatId || code == null) {
                    return;
                }

                if (id.Value >= _nextId && id.Value < uint.MaxValue) {
                    _nextId = id.Value + 1U;
                }

                if (_codesById.TryGetValue(id.Value, out string? existingCode)) {
                    // An id the target already uses for another code cannot also stand for this one.
                    if (!string.Equals(existingCode, code, StringComparison.Ordinal)) {
                        return;
                    }
                } else {
                    _codesById.Add(id.Value, code);
                }

                if (!_idsByCode.TryGetValue(code, out uint first)) {
                    first = id.Value;
                    _idsByCode.Add(code, first);
                }

                if (!_canonicalIds.ContainsKey(id.Value)) {
                    _canonicalIds.Add(id.Value, first);
                }

                if (listed) {
                    _listedCodes.Add(code);
                }
            }
        }

        private static IEnumerable<OfficeXmlNode> CopyStyleEntries(OfficeXmlNode root, string collection, string name) =>
            ExcelStylesheet.StyleChildren(ExcelStylesheet.StyleCollection(root, collection), name);

        // Keep comments, extension markup and the namespace bindings used by compatibility attributes on copied entries.
        private static OfficeXmlNode CopyStyleEntry(OfficeXmlNode entry, OfficeXmlNode target) {
            byte[] xml = entry.OuterXmlPreservingMarkup();
            OfficeXmlTree destination = target.Tree!;
            OfficeXmlTree fragment = OfficeXmlTree.Parse(xml, xml.Length, destination.Namespaces);
            var copied = new OfficeXmlNode(fragment, fragment.Root);
            ExcelStylesheet.CopyCompatibilityContext(entry, copied);
            int sourceUri = fragment.UriIdOf(fragment.Root);
            int destinationUri = destination.UriIdOf(destination.Root);
            if (sourceUri != destinationUri) fragment.RemapNamespaceUri(sourceUri, destinationUri);
            return copied;
        }

        private static void AppendStyleEntry(OfficeXmlNode target, OfficeXmlNode source, OfficeXmlNode entry, uint count) {
            // The standalone fragment declared inherited prefixes for comparison. Remove only declarations
            // the target supplies, once the original bindings have been used to find an existing style.
            OfficeXmlTree fragment = entry.Tree!;
            for (int index = fragment.AttributeCountOf(fragment.Root) - 1; index >= 0; index--) {
                fragment.GetAttributeAt(fragment.Root, index, out int ns, out string name, out string uri);
                if (ns != OfficeXmlNamespaces.Xmlns || source.Attribute(ns, name) != null) continue;
                for (OfficeXmlNode scope = target; scope.Exists; scope = scope.Parent) {
                    string? binding = scope.Attribute(ns, name);
                    if (binding == null) continue;
                    if (binding == uri) entry.RemoveAttribute(ns, name);
                    break;
                }
            }
            target.InsertFragment(entry.Tree!, ExcelStylesheet.TerminalExtension(target), default);
            target.SetUInt32Attribute("count", count);
        }

        private static void RemapStyleReference(OfficeXmlNode format, string name, IReadOnlyDictionary<uint, uint> map) {
            // A missing reference means entry 0, which maps like any other. Keep unreadable attributes as stored.
            string? value = format.Attribute(name);
            uint? id = value == null ? 0U : OfficeXmlViewValues.ParseUInt32(value);
            if (id is uint index) {
                format.SetUInt32Attribute(name, map.TryGetValue(index, out uint mapped) ? mapped : index);
            }
        }

        // Built on the first style merge rather than in the workbook type's initializer.
        private static class StyleMergeKeys {
            internal static readonly string NoneFill = CreateFillKey("none");
            internal static readonly string Gray125Fill = CreateFillKey("gray125");

            private static string CreateFillKey(string pattern) {
                OfficeXmlNode fill = OfficeXmlNode.None.CreateElement(StyleNamespace, "fill");
                fill.Append(fill.CreateElement(StyleNamespace, "patternFill")).SetAttribute("patternType", pattern);
                return BuildStyleKey(fill);
            }
        }

        /// <summary>
        /// Builds the key a font, fill, border or dxf is matched by. Forms that are written differently but draw nothing
        /// different share a key: a border side with no line style is left out, so Excel's default border with its empty
        /// sides matches an empty border, a fill with no pattern matches the none pattern, whatever colors either stores,
        /// and the automatic font color matches a font without one. A dxf is keyed as written:
        /// it overrides only what it names, so these forms are not taken as equal inside one.
        /// </summary>
        private static string BuildEntryKey(OfficeXmlNode entry) {
            if (entry.Is(StyleNamespace, "fill") && entry.FirstChild.IsNone && !entry.HasAttributes
                && string.IsNullOrWhiteSpace(entry.InnerText)) {
                return StyleMergeKeys.NoneFill;
            }
            if (entry.Is(StyleNamespace, "fill") && ExcelStylesheet.StyleCollection(entry, "patternFill").Attribute("patternType") == "none") {
                return StyleMergeKeys.NoneFill;
            }

            return BuildStyleKey(entry, entry.Is(StyleNamespace, "border") ? IsEmptyBorderSide : entry.Is(StyleNamespace, "font") ? IsAutomaticColor : null);
        }

        // A font without a color has the automatic one.
        private static bool IsAutomaticColor(OfficeXmlNode part) => part.Is(StyleNamespace, "color") && part.FirstChild.IsNone
            && part.Attributes().All(static attribute => attribute.NamespaceUri.Length == 0 && attribute.LocalName == "auto" && attribute.Value is ("1" or "true"));

        private static bool IsEmptyBorderSide(OfficeXmlNode side) {
            if (side.NamespaceId != StyleNamespace
                || !BorderSideNames.Contains(side.LocalName)
                || side.Children().ToList().Exists(static child => !child.Is(StyleNamespace, "color")) || !string.IsNullOrWhiteSpace(side.InnerText)) {
                return false;
            }

            // A side without a style draws no line, as does the none style.
            return side.Attributes().All(attribute => attribute.NamespaceUri.Length == 0 && attribute.LocalName == "style" && attribute.Value == "none");
        }

        /// <summary>Whether an alignment or protection element says only what a format without it has too.</summary>
        private static bool IsDefaultFormatPart(OfficeXmlNode part) =>
            (part.Is(StyleNamespace, "alignment") || part.Is(StyleNamespace, "protection")) && part.FirstChild.IsNone
            && part.Attributes().All(static attribute => attribute.NamespaceUri.Length == 0 && attribute.LocalName switch {
                "horizontal" => attribute.Value == "general",
                "vertical" => attribute.Value == "bottom",
                "locked" => attribute.Value is "1" or "true",
                _ => attribute.Value is "0" or "false"
            });

        /// <summary>
        /// Builds a key that is equal for two style entries exactly when they hold the same elements, attributes and text,
        /// whatever namespace prefixes their packages use.
        /// </summary>
        private static string BuildStyleKey(OfficeXmlNode element, Func<OfficeXmlNode, bool>? omit = null) {
            var builder = new StringBuilder();
            AppendStyleKey(builder, element, omit);
            return builder.ToString();
        }

        private static void AppendStyleKey(StringBuilder builder, OfficeXmlNode element, Func<OfficeXmlNode, bool>? omit = null, bool cellFormat = false) {
            builder.Append('<').Append(element.NamespaceUri).Append('|').Append(element.LocalName);
            if (element.HasAttributes) {
                IEnumerable<OfficeXmlAttribute> attributes = element.Attributes()
                    .Where(attribute => !cellFormat || attribute.NamespaceUri.Length != 0
                        || !CellFormatReferenceAttributes.Contains(attribute.LocalName) && attribute.Value is not ("0" or "false"))
                    .OrderBy(_ => _.NamespaceUri, StringComparer.Ordinal)
                    .ThenBy(_ => _.LocalName, StringComparer.Ordinal);
                foreach (OfficeXmlAttribute attribute in attributes) {
                    builder.Append(' ').Append(attribute.NamespaceUri).Append('|').Append(attribute.LocalName).Append('=');
                    AppendKeyText(builder, attribute.Value);
                    if (attribute.NamespaceUri == OfficeXmlNamespaces.KnownUri(OfficeXmlNamespaces.MarkupCompatibility)
                        || (attribute.NamespaceUri.Length == 0 && attribute.LocalName == "Requires"
                            && element.Is(OfficeXmlNamespaces.MarkupCompatibility, "Choice"))) {
                        AppendCompatibilityBindings(builder, element, attribute.Value);
                    }
                }
            }

            builder.Append('>');
            OfficeXmlTree tree = element.Tree!;
            for (int node = tree.FirstChildOf(element.Node); node != OfficeXmlTree.NoNode; node = tree.NextSiblingOf(node)) {
                if (tree.KindOf(node) == OfficeXmlTreeNodeKind.Text) {
                    string text = tree.GetText(node);
                    if (element.NamespaceId != StyleNamespace || !string.IsNullOrWhiteSpace(text)) {
                        AppendKeyText(builder.Append('#'), text);
                    }
                    continue;
                }

                var child = new OfficeXmlNode(tree, node);
                if (omit?.Invoke(child) != true) {
                    AppendStyleKey(builder, child);
                }
            }

            builder.Append("</>");
        }

        private static void AppendCompatibilityBindings(StringBuilder builder, OfficeXmlNode element, string value) {
            foreach (string token in value.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)) {
                int colon = token.IndexOf(':');
                string prefix = colon < 0 ? token : token.Substring(0, colon);
                string? uri = null;
                for (OfficeXmlNode scope = element; scope.Exists && uri == null; scope = scope.Parent) {
                    uri = scope.Attribute(OfficeXmlNamespaces.Xmlns, prefix);
                }
                AppendKeyText(builder, uri);
            }
        }

        // Length-prefixed, so no value can run into the text that follows it.
        private static void AppendKeyText(StringBuilder builder, string? text) {
            text ??= string.Empty;
            builder.Append(text.Length.ToString(CultureInfo.InvariantCulture)).Append(':').Append(text);
        }

        private sealed class WorkbookStyleColorResolver {
            private const string Excel2010Namespace = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";

            private readonly ExcelPartRef _workbook;
            private readonly OfficeXmlNode _palette;
            private OfficeXmlNode? _colorScheme;

            internal WorkbookStyleColorResolver(ExcelPartRef workbook, OfficeXmlNode stylesheet) {
                _workbook = workbook;
                _palette = ExcelStylesheet.StyleCollection(ExcelStylesheet.StyleCollection(stylesheet, "colors"), "indexedColors");
            }

            internal void NormalizeStyleColors(OfficeXmlNode entry) {
                foreach (OfficeXmlNode color in StyleColors(entry)) {
                    NormalizeColor(color);
                }
            }

            /// <summary>Keys a copy that keeps any references both workbooks resolve to the same color.</summary>
            internal string? StyleKeyKeepingReferencesResolvedAlike(OfficeXmlNode entry, WorkbookStyleColorResolver target) {
                if (!StyleColors(entry).Any(color => ResolvesAlike(color, target))) return null;

                OfficeXmlNode bound = entry.Clone();
                foreach (OfficeXmlNode color in StyleColors(bound)) {
                    if (!ResolvesAlike(color, target)) NormalizeColor(color);
                }
                return BuildEntryKey(bound);
            }

            /// <summary>Preserves worksheet-level colors such as tab colors, color scales, data bars and sparklines.</summary>
            internal void BindWorksheetColors(OfficeXmlNode node, WorkbookStyleColorResolver target) {
                if (node.Is(StyleNamespace, "sheetData")) return;

                bool isColor = node.NamespaceId == StyleNamespace && node.LocalName is ("tabColor" or "color" or "fgColor" or "bgColor");
                bool isExtensionColor = node.NamespaceUri == Excel2010Namespace && node.LocalName is
                    "color" or "fillColor" or "borderColor" or "negativeFillColor" or "negativeBorderColor" or "axisColor"
                    or "colorSeries" or "colorNegative" or "colorAxis" or "colorMarkers"
                    or "colorFirst" or "colorLast" or "colorHigh" or "colorLow";
                if ((isColor || (isExtensionColor && HasColorReference(node))) && !ResolvesAlike(node, target)) {
                    NormalizeColor(node);
                }

                foreach (OfficeXmlNode child in node.Children()) {
                    BindWorksheetColors(child, target);
                }
            }

            private static bool HasColorReference(OfficeXmlNode color) =>
                !color.HasAttribute("rgb") && (color.HasAttribute("theme") || color.HasAttribute("indexed"));

            private bool ResolvesAlike(OfficeXmlNode color, WorkbookStyleColorResolver other) {
                if (!HasColorReference(color)) return false;
                string? argb = Resolve(color);
                return argb != null && string.Equals(argb, other.Resolve(color), StringComparison.Ordinal);
            }

            private OfficeXmlNode ColorScheme() =>
                _colorScheme ??= ExcelThemeColorResolver.FindColorScheme(_workbook.Theme.Root);

            private string? Resolve(OfficeXmlNode color) =>
                ExcelThemeColorResolver.Resolve(color, ColorScheme, _palette);

            private void NormalizeColor(OfficeXmlNode color) {
                string? argb = Resolve(color);
                if (argb == null) return;

                color.SetAttribute("rgb", argb);
                color.RemoveAttribute("theme");
                color.RemoveAttribute("indexed");
                color.RemoveAttribute("tint");
            }

            private static IEnumerable<OfficeXmlNode> StyleColors(OfficeXmlNode entry) {
                switch (entry.LocalName) {
                    case "font":
                        foreach (OfficeXmlNode color in ExcelStylesheet.StyleChildren(entry, "color")) yield return color;
                        break;
                    case "fill":
                        foreach (OfficeXmlNode pattern in ExcelStylesheet.StyleChildren(entry, "patternFill")) {
                            foreach (OfficeXmlNode color in ExcelStylesheet.StyleChildren(pattern, "fgColor")) yield return color;
                            foreach (OfficeXmlNode color in ExcelStylesheet.StyleChildren(pattern, "bgColor")) yield return color;
                        }
                        foreach (OfficeXmlNode gradient in ExcelStylesheet.StyleChildren(entry, "gradientFill")) {
                            foreach (OfficeXmlNode stop in ExcelStylesheet.StyleChildren(gradient, "stop")) {
                                foreach (OfficeXmlNode color in ExcelStylesheet.StyleChildren(stop, "color")) yield return color;
                            }
                        }
                        break;
                    case "border":
                        foreach (string sideName in BorderSideNames) {
                            foreach (OfficeXmlNode side in ExcelStylesheet.StyleChildren(entry, sideName)) {
                                foreach (OfficeXmlNode color in ExcelStylesheet.StyleChildren(side, "color")) yield return color;
                            }
                        }
                        break;
                    case "dxf":
                        foreach (OfficeXmlNode font in ExcelStylesheet.StyleChildren(entry, "font")) {
                            foreach (OfficeXmlNode color in StyleColors(font)) yield return color;
                        }
                        foreach (OfficeXmlNode fill in ExcelStylesheet.StyleChildren(entry, "fill")) {
                            foreach (OfficeXmlNode color in StyleColors(fill)) yield return color;
                        }
                        foreach (OfficeXmlNode border in ExcelStylesheet.StyleChildren(entry, "border")) {
                            foreach (OfficeXmlNode color in StyleColors(border)) yield return color;
                        }
                        break;
                }
            }
        }
    }
}
