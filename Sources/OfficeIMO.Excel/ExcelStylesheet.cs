using System.Runtime.CompilerServices;
using System.Text;
using System.Xml;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    /// <summary>Editable stylesheet markup with stable physical nodes and indexes over the effective style entries.</summary>
    internal sealed partial class ExcelStylesheet {
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
        private static readonly string[] Collections = {
            "numFmts", "fonts", "fills", "borders", "cellStyleXfs", "cellXfs", "cellStyles", "dxfs", "tableStyles", "colors", "extLst"
        };

        private static readonly ConditionalWeakTable<OfficeXmlTree, CompatibilityTarget> CompatibilityTargets = new();
        private readonly OfficeXmlTree _tree;
        private CustomNumberFormatIndex? _customNumberFormats;

        private ExcelStylesheet(OfficeXmlTree tree, OfficeOpenXmlFileFormatVersion compatibilityVersion) {
            _tree = tree;
            if (compatibilityVersion != OfficeOpenXmlFileFormatVersion.Office2007) {
                CompatibilityTargets.Add(tree, new CompatibilityTarget(compatibilityVersion));
            }
            Root = new OfficeXmlNode(tree, tree.Root);
            if (!Root.Is(Spreadsheet, "styleSheet")) throw new XmlException("Expected an Excel stylesheet.");
            if (OfficeXmlNamespaces.IsStrictUriId(tree.UriIdOf(tree.Root))) tree.UseRootNamespaceForNewElements();
        }

        internal OfficeXmlNode Root { get; }

        internal bool Changed => _tree.IsChanged;
        internal int Version => _tree.Version;

        internal static ExcelStylesheet Parse(byte[] bytes,
            OfficeOpenXmlFileFormatVersion compatibilityVersion = OfficeOpenXmlFileFormatVersion.Office2007) {
            if (bytes.Length == 0) bytes = Encoding.UTF8.GetBytes(
                "<?xml version=\"1.0\" encoding=\"utf-8\"?><x:styleSheet xmlns:x=\""
                + SpreadsheetXmlContent.SpreadsheetNamespace + "\" />");
            return new ExcelStylesheet(OfficeXmlTree.Parse(bytes, bytes.Length, new OfficeXmlNamespaces.Table()), compatibilityVersion);
        }

        internal static ExcelStylesheet Parse(Stream input, CancellationToken cancellationToken) {
            using var output = new MemoryStream();
            byte[] buffer = System.Buffers.ArrayPool<byte>.Shared.Rent(8192);
            try {
                int count;
                while ((count = input.Read(buffer, 0, buffer.Length)) != 0) {
                    cancellationToken.ThrowIfCancellationRequested();
                    output.Write(buffer, 0, count);
                }
                cancellationToken.ThrowIfCancellationRequested();
                byte[] bytes = output.ToArray();
                ValidateXml(bytes, cancellationToken);
                return Parse(bytes);
            } finally {
                System.Buffers.ArrayPool<byte>.Shared.Return(buffer);
            }
        }

        internal static void ValidateXml(byte[] bytes, CancellationToken cancellationToken, long maxCharacters = 0) {
            if (bytes.Length == 0) return;
            using var stream = new MemoryStream(bytes, writable: false);
            ValidateXml(stream, cancellationToken, maxCharacters);
        }

        internal static void ValidateXml(Stream stream, CancellationToken cancellationToken, long maxCharacters) {
            var settings = new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, MaxCharactersInDocument = maxCharacters };
            cancellationToken.ThrowIfCancellationRequested();
            using var cancellable = cancellationToken.CanBeCanceled ? new OfficeCancellationReadStream(stream, cancellationToken) : null;
            using XmlReader reader = XmlReader.Create(cancellable ?? stream, settings);
            while (reader.Read()) cancellationToken.ThrowIfCancellationRequested();
        }

        internal byte[] Write() {
            using var output = new MemoryStream();
            Write(output);
            return output.ToArray();
        }

        internal void Write(Stream output) {
            var writer = new OfficeXmlUtf8Writer { Target = output };
            _tree.WriteTo(writer, spaceBeforeEmptyElementClose: true);
            writer.Flush();
        }

        internal OfficeXmlNode GetOrAddCollection(string name) {
            OfficeXmlNode existing = StyleCollection(Root, name);
            if (existing.Exists) return existing;
            int rank = Array.IndexOf(Collections, name);
            OfficeXmlNode preceding = default;
            for (int index = rank - 1; index >= 0 && preceding.IsNone; index--) preceding = StyleCollection(Root, Collections[index]);
            for (int index = rank + 1; index < Collections.Length; index++) {
                OfficeXmlNode following = StyleCollection(Root, Collections[index]);
                if (following.IsNone) continue;
                // Keep the new collection within the selected branch when the neighboring collections are conditional.
                // Another branch can already provide its own collection with this name.
                if (preceding.Exists && preceding.Parent != Root
                    && (following.Parent == Root || !preceding.IsInside(following.Parent))) {
                    return preceding.InsertAfterSelf(CreateStyleElement(name));
                }
                return following.Parent.InsertBefore(CreateStyleElement(name), following);
            }
            return preceding.Exists && preceding.Parent != Root
                ? preceding.InsertAfterSelf(CreateStyleElement(name))
                : Root.Append(CreateStyleElement(name));
        }

        private OfficeXmlNode CreateStyleElement(string name) => Root.CreateElement(Spreadsheet, name);

        internal static OfficeXmlNode StyleCollection(OfficeXmlNode root, string name) =>
            StyleChildren(root, name).FirstOrDefault();

        /// <summary>Enumerates style indexes without counting any entry from an unselected compatibility branch.</summary>
        internal static IEnumerable<OfficeXmlNode> StyleChildren(OfficeXmlNode parent, string name) =>
            StyleChildren(parent, name, CompatibilityVersion(parent));

        private static OfficeXmlNode CloneStyleForEdit(OfficeXmlNode source) {
            OfficeXmlTree fragment = source.Tree!.CopyFragment(source.Node);
            var clone = new OfficeXmlNode(fragment, fragment.Root);
            CopyCompatibilityContext(source, clone);
            return clone;
        }

        private OfficeXmlNode CreateStyleCandidate(string name) {
            OfficeXmlTree fragment = _tree.CreateFragment(Spreadsheet, name, 8);
            return new OfficeXmlNode(fragment, fragment.Root);
        }

        /// <summary>Checks compatibility declarations for a binary writer that cannot carry them into its output.</summary>
        internal static void ValidateCompatibility(OfficeXmlNode stylesheet, CancellationToken cancellationToken) {
            if (stylesheet.IsNone) return;
            OfficeOpenXmlFileFormatVersion version = CompatibilityVersion(stylesheet);
            byte[] markup = stylesheet.OuterXmlPreservingMarkup();
            var reader = new OfficeXmlPullReader(markup, markup.Length, processMarkupCompatibility: true,
                supportsCompatibilityNamespace: uri => IsUnderstoodSpreadsheetNamespace(uri, version));
            while (reader.Read()) cancellationToken.ThrowIfCancellationRequested();
        }

        internal static void CopyCompatibilityContext(OfficeXmlNode source, OfficeXmlNode fragment) {
            if (source.Tree is { } tree && fragment.Tree is { } fragmentTree && tree != fragmentTree
                && CompatibilityTargets.TryGetValue(tree, out CompatibilityTarget? target)) {
                CompatibilityTargets.Add(fragmentTree, target);
            }

            const int compatibility = OfficeXmlNamespaces.MarkupCompatibility;
            SortedSet<string>? process = null;
            SortedSet<string>? ignorable = null;
            HashSet<string>? localProcessNamespaces = null;
            for (OfficeXmlNode ancestor = source.Parent; ancestor.Exists; ancestor = ancestor.Parent) {
                if (ancestor.Attribute(compatibility, "Ignorable") is string inheritedIgnorable) {
                    // ProcessContent already on the clone can still depend on an ancestor's Ignorable declaration.
                    localProcessNamespaces ??= ReadProcessContentNamespaces(fragment);
                    foreach (string prefix in Tokens(inheritedIgnorable)) {
                        if (ResolvePrefix(ancestor, prefix) is string uri && localProcessNamespaces.Contains(uri))
                            AddIgnorablePrefix(prefix, uri);
                    }
                }

                if (ancestor.Attribute(compatibility, "ProcessContent") is not string names) continue;
                foreach (string name in Tokens(names)) {
                    int colon = QualifiedNameColon(name);
                    if (colon < 0) continue;
                    string? uri = ResolvePrefix(ancestor, name.Substring(0, colon));
                    string localName = name.Substring(colon + 1);
                    if (string.IsNullOrEmpty(uri) || !StyleSubtree(fragment).Any(child =>
                        child.NamespaceUri == uri && (localName == "*" || child.LocalName == localName) && !ProcessesContent(child))) continue;

                    string prefix = AddIgnorablePrefix(name.Substring(0, colon), uri!);
                    (process ??= new SortedSet<string>(Tokens(fragment.Attribute(compatibility, "ProcessContent") ?? ""), StringComparer.Ordinal))
                        .Add(prefix + name.Substring(colon));
                }
            }
            if (process != null) fragment.SetAttribute(compatibility, "ProcessContent", string.Join(" ", process));
            if (ignorable != null) fragment.SetAttribute(compatibility, "Ignorable", string.Join(" ", ignorable));

            string AddIgnorablePrefix(string requested, string uri) {
                string prefix = requested;
                for (int suffix = 1; ResolvePrefix(fragment, prefix) is string binding && binding != uri; suffix++) {
                    prefix = requested + suffix.ToString(System.Globalization.CultureInfo.InvariantCulture);
                }
                if (ResolvePrefix(fragment, prefix) == null) fragment.SetAttribute(OfficeXmlNamespaces.Xmlns, prefix, uri);
                (ignorable ??= new SortedSet<string>(Tokens(fragment.Attribute(compatibility, "Ignorable") ?? ""), StringComparer.Ordinal))
                    .Add(prefix);
                return prefix;
            }

            static HashSet<string> ReadProcessContentNamespaces(OfficeXmlNode root) {
                var namespaces = new HashSet<string>(StringComparer.Ordinal);
                foreach (OfficeXmlNode element in StyleSubtree(root)) {
                    if (element.Attribute(OfficeXmlNamespaces.MarkupCompatibility, "ProcessContent") is not string names) continue;
                    foreach (string name in Tokens(names)) {
                        int colon = QualifiedNameColon(name);
                        if (colon >= 0 && ResolvePrefix(element, name.Substring(0, colon)) is string uri) namespaces.Add(uri);
                    }
                }
                return namespaces;
            }

            static int QualifiedNameColon(string name) {
                int colon = name.IndexOf(':');
                return colon > 0 && colon < name.Length - 1 && name.IndexOf(':', colon + 1) < 0 ? colon : -1;
            }

            static IEnumerable<OfficeXmlNode> StyleSubtree(OfficeXmlNode root) {
                OfficeXmlNode child = root;
                while (child.Exists) {
                    yield return child;
                    OfficeXmlNode next = child.FirstChild;
                    if (next.IsNone) {
                        for (OfficeXmlNode ancestor = child; ancestor != root; ancestor = ancestor.Parent) {
                            next = ancestor.NextSibling;
                            if (next.Exists) break;
                        }
                    }
                    child = next;
                }
            }
        }

        private static OfficeOpenXmlFileFormatVersion CompatibilityVersion(OfficeXmlNode node) =>
            node.Tree is { } tree && CompatibilityTargets.TryGetValue(tree, out CompatibilityTarget? target)
                ? target.Version : OfficeOpenXmlFileFormatVersion.Office2007;

        /// <summary>Returns the selected style children, including opaque elements for writers that must reject them.</summary>
        internal static IEnumerable<OfficeXmlNode> EffectiveStyleChildren(OfficeXmlNode parent, Action<OfficeXmlNode>? visitContainer = null) =>
            StyleChildren(parent, null, CompatibilityVersion(parent), visitContainer);

        private static IEnumerable<OfficeXmlNode> StyleChildren(OfficeXmlNode parent, string? name,
            OfficeOpenXmlFileFormatVersion version, Action<OfficeXmlNode>? visitContainer = null) {
            visitContainer?.Invoke(parent);
            foreach (OfficeXmlNode child in parent.Children()) {
                if (child.NamespaceId == Spreadsheet) {
                    if (name == null || child.LocalName == name) yield return child;
                    continue;
                }

                OfficeXmlNode wrapper;
                if (child.Is(OfficeXmlNamespaces.MarkupCompatibility, "AlternateContent")) {
                    wrapper = SelectBranch(child, version);
                } else if (ProcessesContent(child)) {
                    wrapper = child;
                } else {
                    if (name == null) yield return child;
                    continue;
                }

                if (wrapper.IsNone) continue;
                foreach (OfficeXmlNode entry in StyleChildren(wrapper, name, version, visitContainer)) yield return entry;
            }
        }

        private static OfficeXmlNode SelectBranch(OfficeXmlNode alternative, OfficeOpenXmlFileFormatVersion version) {
            foreach (OfficeXmlNode branch in alternative.Children()) {
                if (branch.Is(OfficeXmlNamespaces.MarkupCompatibility, "Fallback")) return branch;
                if (!branch.Is(OfficeXmlNamespaces.MarkupCompatibility, "Choice")) continue;
                string? requires = branch.Attribute("Requires");
                if (string.IsNullOrWhiteSpace(requires)) continue;
                if (Tokens(requires!).All(prefix => IsUnderstoodSpreadsheetNamespace(ResolvePrefix(branch, prefix), version))) return branch;
            }
            return default;
        }

        private static bool ProcessesContent(OfficeXmlNode target) {
            for (OfficeXmlNode declaration = target; declaration.Exists; declaration = declaration.Parent) {
                if (declaration.Attribute(OfficeXmlNamespaces.MarkupCompatibility, "ProcessContent") is not string names) continue;
                foreach (string name in Tokens(names)) {
                    int colon = name.IndexOf(':');
                    if (colon <= 0 || colon == name.Length - 1 || name.IndexOf(':', colon + 1) >= 0) continue;
                    string local = name.Substring(colon + 1);
                    if (local != target.LocalName && local != "*") continue;
                    if (ResolvePrefix(declaration, name.Substring(0, colon)) == target.NamespaceUri) return true;
                }
            }
            return false;
        }

        private sealed class CompatibilityTarget {
            internal CompatibilityTarget(OfficeOpenXmlFileFormatVersion version) => Version = version;
            internal OfficeOpenXmlFileFormatVersion Version { get; }
        }

        internal static bool IsUnderstoodSpreadsheetNamespace(string? uri, OfficeOpenXmlFileFormatVersion version) => uri switch {
            SpreadsheetXmlContent.SpreadsheetNamespace or SpreadsheetXmlContent.StrictSpreadsheetNamespace
                or "http://schemas.openxmlformats.org/markup-compatibility/2006" or "http://www.w3.org/XML/1998/namespace" => true,
            "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
                or "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac" => (int)version >= (int)OfficeOpenXmlFileFormatVersion.Office2010,
            "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"
                or "http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac"
                or "http://schemas.microsoft.com/office/spreadsheetml/2011/1/main" => (int)version >= (int)OfficeOpenXmlFileFormatVersion.Office2013,
            "http://schemas.microsoft.com/office/spreadsheetml/2014/revision"
                or "http://schemas.microsoft.com/office/spreadsheetml/2015/revision2"
                or "http://schemas.microsoft.com/office/spreadsheetml/2016/revision3" => (int)version >= (int)OfficeOpenXmlFileFormatVersion.Office2016,
            "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata" => (int)version >= (int)OfficeOpenXmlFileFormatVersion.Office2019,
            _ => false
        };

        private static string? ResolvePrefix(OfficeXmlNode scope, string prefix) {
            if (prefix == "xml") return "http://www.w3.org/XML/1998/namespace";
            for (OfficeXmlNode node = scope; node.Exists; node = node.Parent) {
                if (node.Attribute(OfficeXmlNamespaces.Xmlns, prefix) is string uri) return uri;
            }
            return null;
        }

        private static string[] Tokens(string value) => value.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries);

        internal OfficeXmlNode DifferentialFormat(uint index) =>
            IndexedEntry(StyleCollection(Root, "dxfs"), "dxf", index);

        internal uint? EditDifferentialFormat(uint? index, Action<OfficeXmlNode> edit) {
            OfficeXmlNode current = index.HasValue ? DifferentialFormat(index.Value) : default;
            OfficeXmlNode candidate = current.Exists ? CloneStyleForEdit(current) : CreateStyleCandidate("dxf");
            edit(candidate);
            EnsureStylePrimitives();
            return candidate.FirstChild.Exists || candidate.Attributes().Count != 0
                ? FindOrAppend(StyleCollection(Root, "dxfs"), "dxf", candidate)
                : null;
        }

        internal uint AppendDifferentialFormat(OfficeXmlNode differential) {
            OfficeXmlNode formats = GetOrAddCollection("dxfs");
            uint index = (uint)StyleChildren(formats, "dxf").Count();
            formats.InsertBefore(differential, TerminalExtension(formats));
            formats.SetUInt32Attribute("count", index + 1U);
            return index;
        }

        internal uint DeriveNumberFormat(uint baseStyle, uint formatId) {
            EnsureStableCellStyleIndexes();
            EnsureStylePrimitives();
            return DeriveNumberFormatCore(baseStyle, formatId);
        }

        internal uint DeriveCustomNumberFormat(uint baseStyle, string code) {
            EnsureStableCellStyleIndexes();
            uint id = CustomNumberFormatId(code);
            EnsureStylePrimitives();
            return DeriveNumberFormatCore(baseStyle, id);
        }

        internal uint DeclareCustomNumberFormat(string code, uint minimumId) {
            EnsureStableCellStyleIndexes();
            uint id = CustomNumberFormatId(code, minimumId);
            EnsureStylePrimitives();
            return id;
        }

        private uint CustomNumberFormatId(string code, uint minimumId = 0) {
            ExcelTextValidation.ThrowIfUnpairedSurrogate(code, nameof(code), "Number format");
            CustomNumberFormatIndex index = _customNumberFormats ??= new CustomNumberFormatIndex(StyleCollection(Root, "numFmts"));
            if (index.IdsByCode.TryGetValue(code, out uint existing)) return existing;

            uint newId = Math.Max(Math.Max(minimumId, ExcelBuiltInNumberFormats.FirstCustomId), checked(index.HighestId + 1U));
            if (index.Table.IsNone) index.Table = GetOrAddCollection("numFmts");
            AppendNumberFormat(index.Table, newId, code, index.Count + 1U);
            index.IdsByCode.Add(code, newId);
            index.HighestId = newId;
            index.Count++;
            return newId;
        }

        private sealed class CustomNumberFormatIndex {
            internal OfficeXmlNode Table;
            internal readonly Dictionary<string, uint> IdsByCode = new(StringComparer.Ordinal);
            internal uint HighestId;
            internal uint Count;

            internal CustomNumberFormatIndex(OfficeXmlNode table) {
                Table = table;
                foreach (OfficeXmlNode item in StyleChildren(table, "numFmt")) {
                    Count++;
                    if (item.UInt32Attribute("numFmtId") is not uint id || item.Attribute("formatCode") is not string code) continue;
                    if (!IdsByCode.ContainsKey(code)) IdsByCode.Add(code, id);
                    HighestId = Math.Max(HighestId, id);
                }
            }
        }

        private uint DeriveNumberFormatCore(uint baseStyle, uint numberFormatId) {
            return DeriveCellFormat(baseStyle, entry => {
                entry.SetUInt32Attribute("numFmtId", numberFormatId);
                entry.SetBooleanAttribute("applyNumberFormat", true);
            });
        }

        /// <summary>Compares two style entries by content; attribute order and namespace declarations do not matter.</summary>
        private static bool SameEntry(OfficeXmlNode first, OfficeXmlNode second) {
            if (first.NamespaceUri != second.NamespaceUri || first.LocalName != second.LocalName) return false;
            List<OfficeXmlAttribute> attributes = SignificantAttributes(first);
            List<OfficeXmlAttribute> others = SignificantAttributes(second);
            if (attributes.Count != others.Count) return false;
            foreach (OfficeXmlAttribute attribute in attributes) {
                if (!others.Any(other => other.NamespaceUri == attribute.NamespaceUri
                    && other.LocalName == attribute.LocalName && other.Value == attribute.Value)) return false;
            }

            List<OfficeXmlNode> children = first.Children().ToList();
            List<OfficeXmlNode> otherChildren = second.Children().ToList();
            if (children.Count != otherChildren.Count) return false;
            if (children.Count == 0) return first.InnerText == second.InnerText;
            for (int index = 0; index < children.Count; index++) {
                if (!SameEntry(children[index], otherChildren[index])) return false;
            }
            return true;

            static List<OfficeXmlAttribute> SignificantAttributes(OfficeXmlNode node) {
                List<OfficeXmlAttribute> values = node.Attributes();
                values.RemoveAll(attribute => attribute.NamespaceUri == "http://www.w3.org/2000/xmlns/");
                return values;
            }
        }

        internal void EnsureStylePrimitives() {
            if (_cellStylePrimitivesEnsured) return;
            OfficeXmlNode fonts = GetOrAddCollection("fonts");
            OfficeXmlNode font = StyleChildren(fonts, "font").FirstOrDefault();
            if (font.IsNone) font = fonts.InsertBefore(CreateStyleElement("font"), TerminalExtension(fonts));
            OfficeTheme theme = OfficeTheme.Default;
            if (font.Child(Spreadsheet, "sz").IsNone) {
                OfficeXmlNode size = CreateStyleElement("sz");
                size.SetDoubleAttribute("val", theme.TypeScale.Body.ToPoints());
                font.Append(size);
            }
            if (font.Child(Spreadsheet, "name").IsNone) {
                OfficeXmlNode name = CreateStyleElement("name");
                name.SetAttribute("val", theme.Fonts.Body.Family);
                font.Append(name);
            }
            SetEntryCount(fonts, "font");

            OfficeXmlNode fills = GetOrAddCollection("fills");
            EnsureFill(fills, "none");
            EnsureFill(fills, "gray125");
            SetEntryCount(fills, "fill");
            EnsurePrimitive("borders", "border", () => CreateStyleElement("border"));
            EnsurePrimitive("cellStyleXfs", "xf", () => CreateDefaultFormat(cellFormat: false));
            EnsurePrimitive("cellXfs", "xf", () => CreateDefaultFormat(cellFormat: true));
            EnsurePrimitive("cellStyles", "cellStyle", () => {
                OfficeXmlNode normal = CreateStyleElement("cellStyle");
                normal.SetAttribute("name", "Normal");
                normal.SetUInt32Attribute("xfId", 0);
                normal.SetUInt32Attribute("builtinId", 0);
                return normal;
            });
            SetEntryCount(GetOrAddCollection("dxfs"), "dxf");
            OfficeXmlNode tableStyles = StyleCollection(Root, "tableStyles");
            if (tableStyles.IsNone) {
                tableStyles = GetOrAddCollection("tableStyles");
                tableStyles.SetUInt32Attribute("count", 0);
                tableStyles.SetAttribute("defaultTableStyle", "TableStyleMedium2");
                tableStyles.SetAttribute("defaultPivotStyle", "PivotStyleLight16");
            }
            SetEntryCount(tableStyles, "tableStyle");
            SetEntryCount(StyleCollection(Root, "numFmts"), "numFmt");
            _cellStylePrimitivesEnsured = true;
        }

        internal int NormalizeCellFormatReferences() {
            EnsureStylePrimitives();
            uint fontCount = Count("fonts", "font");
            uint fillCount = Count("fills", "fill");
            uint borderCount = Count("borders", "border");
            uint styleCount = Count("cellStyleXfs", "xf");
            int formatCount = 0;
            foreach (OfficeXmlNode format in StyleChildren(StyleCollection(Root, "cellXfs"), "xf")) {
                ResetOutOfRange(format, "fontId", fontCount);
                ResetOutOfRange(format, "fillId", fillCount);
                ResetOutOfRange(format, "borderId", borderCount);
                ResetOutOfRange(format, "xfId", styleCount);
                formatCount++;
            }
            return formatCount;

            uint Count(string collection, string entry) =>
                (uint)StyleChildren(StyleCollection(Root, collection), entry).Count();

            static void ResetOutOfRange(OfficeXmlNode format, string name, uint count) {
                if (format.UInt32Attribute(name) >= count) format.SetUInt32Attribute(name, 0U);
            }
        }

        private void EnsurePrimitive(string collection, string name, Func<OfficeXmlNode> create) {
            OfficeXmlNode table = GetOrAddCollection(collection);
            if (!StyleChildren(table, name).Any()) table.InsertBefore(create(), TerminalExtension(table));
            SetEntryCount(table, name);
        }

        private void EnsureFill(OfficeXmlNode fills, string type) {
            if (StyleChildren(fills, "fill").Any(fill => fill.Child(Spreadsheet, "patternFill").Attribute("patternType") == type)) return;
            OfficeXmlNode candidate = CreateStyleElement("fill");
            candidate.Append(CreateStyleElement("patternFill")).SetAttribute("patternType", type);
            fills.InsertBefore(candidate, TerminalExtension(fills));
        }

        private OfficeXmlNode CreateDefaultFormat(bool cellFormat, bool detached = false) {
            OfficeXmlNode format = detached ? CreateStyleCandidate("xf") : CreateStyleElement("xf");
            format.SetUInt32Attribute("numFmtId", 0);
            format.SetUInt32Attribute("fontId", 0);
            format.SetUInt32Attribute("fillId", 0);
            format.SetUInt32Attribute("borderId", 0);
            if (cellFormat) format.SetUInt32Attribute("xfId", 0);
            return format;
        }

        private static void SetEntryCount(OfficeXmlNode table, string name) {
            if (table.IsNone) return;
            uint count = (uint)StyleChildren(table, name).Count();
            if (table.UInt32Attribute("count") != count) table.SetUInt32Attribute("count", count);
        }

        private static void AppendNumberFormat(OfficeXmlNode table, uint id, string code, uint count) {
            OfficeXmlNode format = table.CreateElement(Spreadsheet, "numFmt");
            format.SetUInt32Attribute("numFmtId", id);
            format.SetAttribute("formatCode", code);
            table.InsertBefore(format, TerminalExtension(table));
            table.SetUInt32Attribute("count", count);
        }

        internal Dictionary<string, uint> PlanNumberFormats(IReadOnlyCollection<string> formats) {
            EnsureDefaultCollection("fonts", "font");
            EnsureDefaultCollection("fills", "fill", defaultFill: true);
            EnsureDefaultCollection("borders", "border");
            EnsureDefaultCollection("cellStyleXfs", "xf");
            OfficeXmlNode cellFormats = EnsureDefaultCollection("cellXfs", "xf", setCount: false);
            if ((ReadUInt32(cellFormats, "count") ?? 0U) == 0U) cellFormats.SetUInt32Attribute("count", 1U);
            OfficeXmlNode numberFormats = GetOrAddCollection("numFmts");

            uint highestId = 0U;
            uint explicitNumberFormatCount = 0;
            var formatIds = new Dictionary<string, uint>(StringComparer.Ordinal);
            foreach (OfficeXmlNode format in StyleChildren(numberFormats, "numFmt")) {
                uint id = ReadUInt32(format, "numFmtId")!.Value;
                highestId = Math.Max(highestId, id);
                explicitNumberFormatCount++;
                if (format.Attribute("formatCode") is string formatCode) formatIds[formatCode] = id;
            }
            uint nextId = Math.Max(ExcelBuiltInNumberFormats.FirstCustomId, highestId + 1U);
            uint numberFormatCount = ReadUInt32(numberFormats, "count") ?? explicitNumberFormatCount;

            var existingFormats = new List<OfficeXmlNode>();
            foreach (OfficeXmlNode format in StyleChildren(cellFormats, "xf")) existingFormats.Add(format);

            uint cellFormatCount = ReadUInt32(cellFormats, "count") ?? (uint)existingFormats.Count;
            var indexes = new Dictionary<string, uint>(formats.Count, StringComparer.Ordinal);
            OfficeXmlNode lastCellFormat = TerminalExtension(cellFormats);
            foreach (string format in formats) {
                if (!formatIds.TryGetValue(format, out uint id)) {
                    id = nextId++;
                    AppendNumberFormat(numberFormats, id, format, ++numberFormatCount);
                    _customNumberFormats = null;
                }
                int formatIndex = existingFormats.FindIndex(format =>
                    ReadUInt32(format, "numFmtId") == id && ReadBoolean(format, "applyNumberFormat"));
                if (formatIndex < 0) {
                    OfficeXmlNode cellFormat = cellFormats.CreateElement(Spreadsheet, "xf");
                    cellFormat.SetUInt32Attribute("numFmtId", id);
                    cellFormat.SetUInt32Attribute("fontId", 0U);
                    cellFormat.SetUInt32Attribute("fillId", 0U);
                    cellFormat.SetUInt32Attribute("borderId", 0U);
                    cellFormat.SetUInt32Attribute("xfId", 0U);
                    cellFormat.SetBooleanAttribute("applyNumberFormat", true);
                    cellFormats.InsertBefore(cellFormat, lastCellFormat);
                    cellFormats.SetUInt32Attribute("count", ++cellFormatCount);
                    formatIndex = existingFormats.Count;
                    existingFormats.Add(cellFormat);
                }
                indexes.Add(format, (uint)formatIndex);
            }
            return indexes;
        }

        private OfficeXmlNode EnsureDefaultCollection(string name, string childName, bool defaultFill = false, bool setCount = true) {
            OfficeXmlNode collection = StyleCollection(Root, name);
            if (collection.IsNone) {
                collection = GetOrAddCollection(name);
                OfficeXmlNode child = collection.Append(collection.CreateElement(Spreadsheet, childName));
                if (defaultFill) child.Append(child.CreateElement(Spreadsheet, "patternFill")).SetAttribute("patternType", "none");
            }
            if (setCount && collection.Attribute("count") == null) {
                uint count = 0;
                foreach (OfficeXmlNode _ in StyleChildren(collection, childName)) count++;
                collection.SetUInt32Attribute("count", count);
            }
            return collection;
        }

        internal static OfficeXmlNode TerminalExtension(OfficeXmlNode node) {
            OfficeXmlNode last = node.LastChild;
            return last.Is(Spreadsheet, "extLst") ? last : default;
        }

        private static uint? ReadUInt32(OfficeXmlNode node, string name) =>
            node.Attribute(name) is string text ? XmlConvert.ToUInt32(text) : null;

        private static bool ReadBoolean(OfficeXmlNode node, string name) =>
            node.Attribute(name) is string text && XmlConvert.ToBoolean(text);

    }
}
