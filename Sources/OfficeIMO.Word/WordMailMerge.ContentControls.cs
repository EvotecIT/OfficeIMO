using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;
using System.Xml.XPath;

namespace OfficeIMO.Word {
    public static partial class WordMailMerge {
        private const string CustomXmlPropertiesNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/customXml";

        private static WordContentControlDataBindingResult ExecuteContentControlDataBindingsCore(WordDocument document, IDictionary<string, string>? values, bool updateCustomXml) {
            WordPartView mainPart = WordPackageView.For(document).Main
                ?? throw new InvalidOperationException("MainDocumentPart is missing.");
            var customXmlCache = new Dictionary<WordPartView, XDocument>();
            var dirtyCustomXmlParts = new HashSet<WordPartView>();
            var missingKeys = new List<string>();
            int bindingCount = 0;
            int updatedContentControls = 0;
            int updatedCustomXmlNodes = 0;

            foreach (var boundControl in EnumerateBoundContentControls(mainPart)) {
                bindingCount++;

                string? value = null;
                bool hasSuppliedValue = values != null && TryGetSuppliedBindingValue(values, boundControl, out value);
                if (!hasSuppliedValue && !TryGetCustomXmlBindingValue(mainPart, boundControl.Binding, customXmlCache, out value)) {
                    missingKeys.Add(GetBindingDisplayKey(boundControl));
                    continue;
                }

                UpdateContentControlText(boundControl.ContentControl, boundControl.Kind, value!);
                document._ownedModel?.MarkChanged();
                updatedContentControls++;

                if (updateCustomXml && hasSuppliedValue
                    && TrySelectCustomXmlBindingNode(mainPart, boundControl.Binding, customXmlCache, out WordPartView customXmlPart, out BoundXmlNode node)) {
                    if (!string.Equals(node.Value, value, StringComparison.Ordinal)) {
                        node.Value = value!;
                        updatedCustomXmlNodes++;
                        dirtyCustomXmlParts.Add(customXmlPart);
                    }
                }
            }

            foreach (WordPartView part in dirtyCustomXmlParts) {
                SaveCustomXmlPart(part, customXmlCache[part]);
            }

            return new WordContentControlDataBindingResult(
                bindingCount,
                updatedContentControls,
                updatedCustomXmlNodes,
                missingKeys.Distinct(StringComparer.OrdinalIgnoreCase).OrderBy(key => key, StringComparer.OrdinalIgnoreCase).ToList());
        }

        /// <summary>Reads the custom XML value a <c>w:dataBinding</c> points to.</summary>
        internal static bool TryReadBoundValue(WordDocument document, OfficeXmlNode binding, out string? value) {
            value = null;
            WordPartView? main = WordPackageView.For(document).Main;
            return main != null && TryGetCustomXmlBindingValue(main, binding, new Dictionary<WordPartView, XDocument>(), out value);
        }

        /// <summary>Writes a value to the custom XML node a <c>w:dataBinding</c> points to.</summary>
        internal static bool TryWriteBoundValue(WordDocument document, OfficeXmlNode binding, string value) {
            WordPartView? main = WordPackageView.For(document).Main;
            var cache = new Dictionary<WordPartView, XDocument>();
            if (main == null || !TrySelectCustomXmlBindingNode(main, binding, cache, out WordPartView part, out BoundXmlNode node)) return false;
            if (!string.Equals(node.Value, value, StringComparison.Ordinal)) {
                node.Value = value;
                SaveCustomXmlPart(part, cache[part]);
            }
            return true;
        }

        private static IEnumerable<BoundContentControl> EnumerateBoundContentControls(WordPartView main) {
            const string contentType = "application/vnd.openxmlformats-officedocument.wordprocessingml.";
            foreach (WordPartView part in EnumerateParts(main)) {
                if (part != main && part.ContentType is not (
                    contentType + "header+xml" or contentType + "footer+xml" or
                    contentType + "footnotes+xml" or contentType + "endnotes+xml" or
                    contentType + "comments+xml" or contentType + "document.glossary+xml")) {
                    continue;
                }
                OfficeXmlNode root = part.Root;
                if (root.NamespaceId != W || root.LocalName is not ("document" or "hdr" or "ftr" or "footnotes" or "endnotes" or "comments" or "glossaryDocument"))
                    continue;

                var controls = new List<BoundContentControl>();
                foreach (OfficeXmlNode control in WordFieldInventory.EnumerateFieldContent(root)) {
                    if (!control.Is(W, "sdt")) continue;
                    OfficeXmlNode properties = control.WChild("sdtPr");
                    OfficeXmlNode binding = properties.WChild("dataBinding");
                    if (binding.Exists) controls.Add(new BoundContentControl(part, control, properties, binding, GetControlKind(control)));
                }
                foreach (BoundContentControl control in controls.OrderBy(control => control.Kind)) yield return control;
            }
        }

        private static IEnumerable<WordPartView> EnumerateParts(WordPartView main) {
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var remaining = new Stack<WordPartView>();
            remaining.Push(main);
            while (remaining.Count > 0) {
                WordPartView part = remaining.Pop();
                if (!seen.Add(part.PartName)) continue;
                yield return part;
                foreach (WordPartView child in part.ChildParts().Reverse()) remaining.Push(child);
            }
        }

        private static ControlKind GetControlKind(OfficeXmlNode control) {
            for (OfficeXmlNode node = control.Parent; node.Exists; node = node.Parent) {
                if (node.NamespaceId != W) continue;
                switch (node.LocalName) {
                    case "p":
                        return ControlKind.Run;
                    case "tr":
                        return ControlKind.Cell;
                    case "tbl":
                        return ControlKind.Row;
                    case "body":
                    case "hdr":
                    case "ftr":
                    case "tc":
                    case "footnote":
                    case "endnote":
                    case "comment":
                    case "docPartBody":
                    case "txbxContent":
                        return ControlKind.Block;
                }
            }
            return ControlKind.Block;
        }

        private static bool TryGetSuppliedBindingValue(IDictionary<string, string> values, BoundContentControl boundControl, out string? value) {
            foreach (string key in GetBindingKeys(boundControl)) {
                if (TryGetValueOrdinalIgnoreCase(values, key, out value)) {
                    return true;
                }
            }

            value = null;
            return false;
        }

        private static bool TryGetValueOrdinalIgnoreCase(IDictionary<string, string> values, string key, out string? value) {
            if (values.TryGetValue(key, out string? exactValue)) {
                value = exactValue;
                return true;
            }

            foreach (var pair in values) {
                if (string.Equals(pair.Key, key, StringComparison.OrdinalIgnoreCase)) {
                    value = pair.Value;
                    return true;
                }
            }

            value = null;
            return false;
        }

        private static IEnumerable<string> GetBindingKeys(BoundContentControl boundControl) {
            string? alias = boundControl.Properties.WChild("alias").WVal();
            if (!string.IsNullOrWhiteSpace(alias)) {
                yield return alias!;
            }

            string? tag = boundControl.Properties.WChild("tag").WVal();
            if (!string.IsNullOrWhiteSpace(tag)) {
                yield return tag!;
            }

            string? xpath = boundControl.Binding.WAttr("xpath");
            if (!string.IsNullOrWhiteSpace(xpath)) {
                yield return xpath!;

                string? storeItemId = boundControl.Binding.WAttr("storeItemID");
                if (!string.IsNullOrWhiteSpace(storeItemId)) {
                    yield return storeItemId + "|" + xpath;
                }
            }
        }

        private static string GetBindingDisplayKey(BoundContentControl boundControl) {
            return GetBindingKeys(boundControl).FirstOrDefault()
                ?? boundControl.Binding.WAttr("xpath")
                ?? boundControl.Binding.WAttr("storeItemID")
                ?? boundControl.Part.PartName;
        }

        private static bool TryGetCustomXmlBindingValue(WordPartView mainPart, OfficeXmlNode binding, Dictionary<WordPartView, XDocument> cache, out string? value) {
            if (TrySelectCustomXmlBindingNode(mainPart, binding, cache, out _, out BoundXmlNode node)) {
                value = node.Value;
                return true;
            }

            value = null;
            return false;
        }

        private static bool TrySelectCustomXmlBindingNode(WordPartView mainPart, OfficeXmlNode binding, Dictionary<WordPartView, XDocument> cache, out WordPartView customXmlPart, out BoundXmlNode node) {
            string? storeItemId = binding.WAttr("storeItemID");
            IEnumerable<WordPartView> parts = mainPart.Parts(WordPackageView.CustomXmlRelationshipType);
            if (!string.IsNullOrWhiteSpace(storeItemId)) {
                var matchingParts = parts
                    .Where(part => string.Equals(GetCustomXmlStoreItemId(part), storeItemId, StringComparison.OrdinalIgnoreCase))
                    .ToList();
                parts = matchingParts;
            }

            foreach (WordPartView part in parts) {
                XDocument document = GetCustomXmlDocument(part, cache);
                if (TrySelectBoundNode(document, binding, out node)) {
                    customXmlPart = part;
                    return true;
                }
            }

            customXmlPart = null!;
            node = default;
            return false;
        }

        private static string? GetCustomXmlStoreItemId(WordPartView part) {
            OfficeXmlNode store = part.FirstPart(WordPackageView.CustomXmlPropertiesRelationshipType)?.Root ?? default;
            return WordXmlNodes.Attribute(store, CustomXmlPropertiesNamespace, "itemID");
        }

        private static XDocument GetCustomXmlDocument(WordPartView part, Dictionary<WordPartView, XDocument> cache) {
            if (cache.TryGetValue(part, out XDocument? document)) {
                return document;
            }

            using (Stream stream = part.OpenRead()) {
                document = XDocument.Load(stream, LoadOptions.PreserveWhitespace);
            }

            cache.Add(part, document);
            return document;
        }

        private static bool TrySelectBoundNode(XDocument document, OfficeXmlNode binding, out BoundXmlNode node) {
            string? xpath = binding.WAttr("xpath");
            if (string.IsNullOrWhiteSpace(xpath)) {
                node = default;
                return false;
            }

            XmlNamespaceManager namespaceManager = CreateNamespaceManager(binding.WAttr("prefixMappings"));
            object result = document.XPathEvaluate(xpath!, namespaceManager);
            if (result is IEnumerable<object> nodes) {
                foreach (object candidate in nodes) {
                    if (candidate is XElement element) {
                        node = BoundXmlNode.FromElement(element);
                        return true;
                    }

                    if (candidate is XAttribute attribute) {
                        node = BoundXmlNode.FromAttribute(attribute);
                        return true;
                    }
                }
            }

            node = default;
            return false;
        }

        private static XmlNamespaceManager CreateNamespaceManager(string? prefixMappings) {
            var manager = new XmlNamespaceManager(new NameTable());
            if (string.IsNullOrWhiteSpace(prefixMappings)) {
                return manager;
            }

            foreach (Match match in Regex.Matches(prefixMappings!, @"xmlns(?::(?<prefix>[\w.-]+))?\s*=\s*(?<quote>['""])(?<uri>.*?)\k<quote>")) {
                string prefix = match.Groups["prefix"].Success ? match.Groups["prefix"].Value : string.Empty;
                string uri = match.Groups["uri"].Value;
                if (!string.IsNullOrWhiteSpace(uri)) {
                    manager.AddNamespace(prefix, uri);
                }
            }

            return manager;
        }

        private static void SaveCustomXmlPart(WordPartView part, XDocument document) {
            using var stream = new MemoryStream();
            document.Save(stream);
            part.ReplaceContent(stream.ToArray());
        }

        private static void UpdateContentControlText(OfficeXmlNode control, ControlKind kind, string value) {
            OfficeXmlNode content = control.WChild("sdtContent");
            if (content.IsNone) content = WordTableXml.AppendContent(control, "sdtContent");
            if (kind == ControlKind.Row) {
                WordTemplateStories.ClearSelectedChildren(content);
                SetFieldResultTextElements(new[] { CreateTextContainer(content, kind) }, value);
                return;
            }

            var text = WordFieldInventory.EnumerateFieldContent(content).Where(node => node.Is(W, "t")).ToList();
            if (text.Count == 0) text.Add(CreateTextContainer(content, kind));
            SetFieldResultTextElements(text, value);
        }

        private static OfficeXmlNode CreateTextContainer(OfficeXmlNode content, ControlKind kind) {
            if (kind == ControlKind.Row) content = WordTableXml.AppendContent(content, "tr");
            if (kind is ControlKind.Row or ControlKind.Cell) content = WordTableXml.AppendContent(content, "tc");
            if (kind != ControlKind.Run) content = WordTableXml.AppendContent(content, "p");
            return WordTableXml.AppendContent(WordTableXml.AppendContent(content, "r"), "t");
        }

        private enum ControlKind { Run, Block, Cell, Row }

        private sealed class BoundContentControl {
            internal BoundContentControl(WordPartView part, OfficeXmlNode control, OfficeXmlNode properties, OfficeXmlNode binding, ControlKind kind) {
                Part = part;
                ContentControl = control;
                Properties = properties;
                Binding = binding;
                Kind = kind;
            }

            internal WordPartView Part { get; }
            internal OfficeXmlNode ContentControl { get; }
            internal OfficeXmlNode Properties { get; }
            internal OfficeXmlNode Binding { get; }
            internal ControlKind Kind { get; }
        }

        private readonly struct BoundXmlNode {
            private readonly XElement? _element;
            private readonly XAttribute? _attribute;

            private BoundXmlNode(XElement? element, XAttribute? attribute) {
                _element = element;
                _attribute = attribute;
            }

            internal string Value {
                get => _attribute?.Value ?? _element?.Value ?? string.Empty;
                set {
                    if (_attribute != null) {
                        _attribute.Value = value;
                    } else if (_element != null) {
                        _element.Value = value;
                    }
                }
            }

            internal static BoundXmlNode FromElement(XElement element) {
                return new BoundXmlNode(element, null);
            }

            internal static BoundXmlNode FromAttribute(XAttribute attribute) {
                return new BoundXmlNode(null, attribute);
            }
        }
    }
}
