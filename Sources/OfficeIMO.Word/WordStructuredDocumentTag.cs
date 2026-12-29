using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    /// <summary>Represents a structured document tag (content control) in a Word document.</summary>
    [PowerForge.Fluent.Fluent]
    public sealed class WordStructuredDocumentTag : WordElement {
        private const int W = OfficeXmlNamespaces.WordprocessingML;
        internal WordDocument Document { get; }
        private readonly OfficeXmlNode _node;
        internal OfficeXmlNode Node => Document.ReadRetainedNode(_node);
        private readonly bool _isBlock;
        internal OfficeXmlNode BlockNode => _isBlock ? Node : default;

        internal WordStructuredDocumentTag(WordDocument document, OfficeXmlNode node, bool isBlock = false) {
            Document = document;
            _node = Document.TrackRetainedNode(node);
            _isBlock = isBlock;
        }

        /// <summary>Gets the alias associated with this content control.</summary>
        public string? Alias => ReadAlias(Node);

        /// <summary>Gets or sets the tag value for this content control.</summary>
        public string? Tag {
            get => ReadTag(Node);
            set => WriteTag(Document, Node, value);
        }

        /// <summary>
        /// Gets or sets the inner text of the content control. When the control is bound to custom XML, setting the text
        /// also writes it to the bound XML node.
        /// </summary>
        public string? Text {
            get => ReadText(Node, _isBlock);
            set {
                WriteText(Document, Node, value ?? string.Empty, _isBlock, preserveExistingSpace: true);
                OfficeXmlNode binding = DataBinding;
                if (binding.Exists) WordMailMerge.TryWriteBoundValue(Document, binding, value ?? string.Empty);
            }
        }

        private static readonly OfficeXmlChildOrder PropertiesOrder = WordXml.ChildOrder(W,
            "rPr", "alias", "tag", "id", "lock", "placeholder", "temporary", "showingPlcHdr", "dataBinding", "label", "tabIndex",
            "equation", "comboBox", "date", "docPartObj", "docPartList", "dropDownList", "picture", "richText", "text", "citation",
            "group", "bibliography");

        private OfficeXmlNode DataBinding => Node.WChild("sdtPr").WChild("dataBinding");

        /// <summary>Gets the XPath of the custom XML node the control is bound to, or <see langword="null"/> when it is not bound.</summary>
        public string? DataBindingXPath => DataBinding.WAttr("xpath");

        /// <summary>Gets the namespace prefix declarations the binding XPath uses, such as <c>xmlns:ns0='urn:example'</c>.</summary>
        public string? DataBindingPrefixMappings => DataBinding.WAttr("prefixMappings");

        /// <summary>Gets the store item identifier of the custom XML part the control is bound to.</summary>
        public string? DataBindingStoreItemId => DataBinding.WAttr("storeItemID");

        /// <summary>
        /// Binds the control to a node of a custom XML part. The control then shows the node's value, setting <see cref="Text"/>
        /// writes the node, and replacing <see cref="WordCustomXmlPart.Xml"/> updates the control. Word keeps the same link.
        /// </summary>
        /// <param name="part">Custom XML part that holds the value.</param>
        /// <param name="xpath">XPath that selects one element or attribute, for example <c>/ns0:order[1]/ns0:customer[1]</c>.</param>
        /// <param name="prefixMappings">
        /// Prefix declarations used by <paramref name="xpath"/>, for example <c>xmlns:ns0='urn:example:orders'</c>.
        /// </param>
        /// <returns>This control.</returns>
        /// <exception cref="ArgumentException">The XPath does not select a node in the part.</exception>
        public WordStructuredDocumentTag Bind(WordCustomXmlPart part, string xpath, string? prefixMappings = null) {
            ArgumentNullException.ThrowIfNull(part);
            if (string.IsNullOrWhiteSpace(xpath)) throw new ArgumentException("The XPath cannot be empty.", nameof(xpath));
            string storeItemId = part.StoreItemId ?? throw new ArgumentException("The custom XML part has no store item identifier.", nameof(part));
            OfficeXmlNode control = Node;
            OfficeXmlNode properties = control.GetOrPrependChild(W, "sdtPr");
            OfficeXmlNode binding = properties.GetOrAddChild(W, "dataBinding", PropertiesOrder);
            string? previousXPath = binding.WAttr("xpath"), previousMappings = binding.WAttr("prefixMappings"), previousStore = binding.WAttr("storeItemID");
            binding.SetAttribute(W, "prefixMappings", string.IsNullOrWhiteSpace(prefixMappings) ? null : prefixMappings);
            binding.SetAttribute(W, "xpath", xpath);
            binding.SetAttribute(W, "storeItemID", storeItemId);
            if (!WordMailMerge.TryReadBoundValue(Document, binding, out string? value)) {
                if (previousStore == null) binding.Remove();
                else {
                    binding.SetAttribute(W, "prefixMappings", previousMappings);
                    binding.SetAttribute(W, "xpath", previousXPath);
                    binding.SetAttribute(W, "storeItemID", previousStore);
                }
                throw new ArgumentException("The XPath does not select an element or attribute in the custom XML part.", nameof(xpath));
            }
            properties.RemoveChildren(W, "showingPlcHdr");
            WriteText(Document, control, value ?? string.Empty, _isBlock, preserveExistingSpace: true);
            return this;
        }

        /// <summary>Removes the control's custom XML binding. The control keeps its current text.</summary>
        public void RemoveDataBinding() {
            OfficeXmlNode binding = DataBinding;
            if (binding.IsNone) return;
            binding.Remove();
            MarkChanged(Document, Node);
        }

        /// <summary>Gets or sets whether the content control text is bold.</summary>
        public bool Bold {
            get => RunProperties.WChild("b").OnOff() == true;
            set => ToggleRunProperty(value, "b", "bCs");
        }

        /// <summary>Gets or sets whether the content control text is italic.</summary>
        public bool Italic {
            get => RunProperties.WChild("i").OnOff() == true;
            set => ToggleRunProperty(value, "i", "iCs");
        }

        /// <summary>Gets or sets whether the content control text is underlined.</summary>
        public bool Underline {
            get => UnderlineToken is { } style && style != WordUnderlineStyle.None;
            set => UnderlineToken = value ? (UnderlineToken is { } style && style != WordUnderlineStyle.None ? style : WordUnderlineStyle.Single) : WordUnderlineStyle.None;
        }

        /// <summary>Gets or sets the underline style; <see langword="null"/> removes the direct value.</summary>
        public OfficeTextDecorationStyle? UnderlineStyle {
            get => UnderlineToken is { } style ? WordTextFormattingMaps.ToOffice(style) : null;
            set => UnderlineToken = value == null ? null : WordTextFormattingMaps.ToWord(value.Value);
        }

        internal WordUnderlineStyle? UnderlineToken {
            get {
                string? token = RunProperties.WChild("u").WVal();
                return token == null ? null : WordXmlEdits.Token(WordUnderlineStyleTokens.TryParse(token, out WordUnderlineStyle style), style, token);
            }
            set {
                OfficeXmlNode properties = EditRunProperties();
                if (value.HasValue)
                    properties.GetOrAddChild(W, "u", WRPrView.Order).SetAttribute(W, "val", WordUnderlineStyleTokens.ToToken(value.Value));
                else
                    WordXmlEdits.RemoveChild(properties, "u");
            }
        }

        /// <summary>Gets or sets the font size for the content control text.</summary>
        public OfficeLength? FontSize {
            get => RunProperties.WChild("sz").WInt32("val") is int size ? OfficeLength.Emus((long)size * 6350) : null;
            set => SetRunValue("sz", value.HasValue ? checked((int)value.Value.ToHalfPoints()).ToString(CultureInfo.InvariantCulture) : null);
        }

        /// <summary>Gets or sets the font family for the content control text.</summary>
        public string? FontFamily {
            get => RunProperties.WChild("rFonts").WAttr("ascii");
            set {
                OfficeXmlNode fonts = EditRunProperties().GetOrAddChild(W, "rFonts", WRPrView.Order);
                string? family = string.IsNullOrEmpty(value) ? null : value;
                fonts.SetAttribute(W, "ascii", family);
                fonts.SetAttribute(W, "hAnsi", family);
                fonts.SetAttribute(W, "eastAsia", family);
                fonts.SetAttribute(W, "cs", family);
            }
        }

        /// <summary>Gets or sets the content control's text color.</summary>
        public OfficeColor? Color {
            get {
                OfficeXmlNode color = RunProperties.WChild("color");
                return color.IsNone ? null : WordRunColor.Read(color.WAttr("themeColor"), color.HasAttribute(W, "themeTint"),
                    color.HasAttribute(W, "themeShade"), color.WVal());
            }
            set {
                OfficeXmlNode properties = EditRunProperties();
                if (!value.HasValue) {
                    WordXmlEdits.RemoveChild(properties, "color");
                    return;
                }
                OfficeXmlNode color = WordXmlEdits.ReplaceChild(properties, "color", WRPrView.Order,
                    WordRunColor.Resolve(value.Value, Document).ToRgbHex());
                color.SetAttribute(W, "themeColor", WordRunColor.ThemeColorToken(value.Value));
            }
        }

        /// <summary>Gets or sets the highlight color applied to the content control text.</summary>
        public WordHighlightColor? Highlight {
            get {
                string? token = RunProperties.WChild("highlight").WVal();
                return token == null ? null : WordXmlEdits.Token(WordOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out WordHighlightColor color), color, token);
            }
            set => SetRunValue("highlight", value.HasValue ? value.Value.ToOpenXmlToken() : null);
        }

        /// <summary>Removes the structured document tag from the document.</summary>
        public void Remove() => Remove(Document, Node);

        /// <summary>
        /// Sets the content control text to bold and returns the instance for chaining.
        /// </summary>
        /// <param name="value">Whether the text should be bold.</param>
        [PowerForge.Fluent.FluentMutator]
        internal WordStructuredDocumentTag SetBold(bool value = true) {
            Bold = value;
            return this;
        }

        /// <summary>
        /// Sets the content control text to italic and returns the instance for chaining.
        /// </summary>
        /// <param name="value">Whether the text should be italic.</param>
        [PowerForge.Fluent.FluentMutator]
        internal WordStructuredDocumentTag SetItalic(bool value = true) {
            Italic = value;
            return this;
        }

        /// <summary>
        /// Sets the underline style and returns the instance for chaining.
        /// </summary>
        /// <param name="underline">Underline style, or <c>null</c> to clear.</param>
        internal WordStructuredDocumentTag SetUnderline(WordUnderlineStyle? underline) {
            UnderlineToken = underline;
            return this;
        }

        /// <summary>
        /// Sets the font size in points and returns the instance for chaining.
        /// </summary>
        /// <param name="fontSize">Font size in points.</param>
        internal WordStructuredDocumentTag SetFontSize(global::OfficeIMO.OfficeLength fontSize) {
            FontSize = fontSize;
            return this;
        }

        /// <summary>
        /// Sets the font family and returns the instance for chaining.
        /// </summary>
        /// <param name="fontFamily">Name of the font family.</param>
        [PowerForge.Fluent.FluentMutator]
        internal WordStructuredDocumentTag SetFontFamily(string fontFamily) {
            FontFamily = fontFamily;
            return this;
        }

        /// <summary>
        /// Sets the text color and returns the instance for chaining.
        /// </summary>
        /// <param name="color">Text color, or <c>null</c> to clear.</param>
        [PowerForge.Fluent.FluentMutator]
        internal WordStructuredDocumentTag SetColor(OfficeColor? color) {
            Color = color;
            return this;
        }

        /// <summary>
        /// Sets the highlight color and returns the instance for chaining.
        /// </summary>
        /// <param name="highlight">Highlight color, or <c>null</c> to clear.</param>
        [PowerForge.Fluent.FluentMutator]
        internal WordStructuredDocumentTag SetHighlight(WordHighlightColor? highlight) {
            Highlight = highlight;
            return this;
        }

        private OfficeXmlNode RunProperties => GetRun(Node, _isBlock, create: false).WChild("rPr");

        private OfficeXmlNode EditRunProperties() {
            MarkChanged(Document, Node);
            return GetRun(Node, _isBlock, create: true).GetOrPrependChild(W, "rPr");
        }

        private void SetRunValue(string name, string? value) {
            OfficeXmlNode properties = EditRunProperties();
            if (value == null) WordXmlEdits.RemoveChild(properties, name);
            else WordXmlEdits.ReplaceChild(properties, name, WRPrView.Order, value);
        }

        private void ToggleRunProperty(bool value, string latin, string complex) {
            OfficeXmlNode properties = EditRunProperties();
            if (value) {
                WordXmlEdits.ReplaceChild(properties, latin, WRPrView.Order);
                WordXmlEdits.ReplaceChild(properties, complex, WRPrView.Order);
            } else {
                WordXmlEdits.RemoveChild(properties, complex);
                WordXmlEdits.RemoveChild(properties, latin);
            }
        }

        internal static string? ReadAlias(OfficeXmlNode node) => node.WChild("sdtPr").WChild("alias").WVal();

        internal static string? ReadTag(OfficeXmlNode node) => node.WChild("sdtPr").WChild("tag").WVal();

        internal static void WriteTag(WordDocument document, OfficeXmlNode node, string? value) {
            OfficeXmlNode properties = node.GetOrPrependChild(W, "sdtPr");
            Child(properties, "tag", create: true).SetAttribute(W, "val", value);
            MarkChanged(document, node);
        }

        internal static string? ReadText(OfficeXmlNode node, bool block = false) {
            OfficeXmlNode text = GetRun(node, block, create: false).WChild("t");
            return text.IsNone ? null : text.InnerText;
        }

        internal static void WriteText(WordDocument document, OfficeXmlNode node, string value, bool block = false,
            bool preserveExistingSpace = false) {
            OfficeXmlNode run = GetRun(node, block, create: true);
            OfficeXmlNode text = run.WChild("t");
            if (text.IsNone) {
                text = Child(run, "t", create: true);
                text.SetAttribute(OfficeXmlNamespaces.Xml, "space", "preserve");
            } else if (!preserveExistingSpace) {
                text.SetAttribute(OfficeXmlNamespaces.Xml, "space", "preserve");
            }
            text.SetInnerText(value);
            MarkChanged(document, node);
        }

        internal static void Remove(WordDocument document, OfficeXmlNode node) {
            document.RemoveContentWithOwnedParts(node);
            MarkChanged(document, node);
        }

        internal static void MarkChanged(WordDocument document, OfficeXmlNode node) {
            if (node.Tree != null && document._ownedModel is { } model) {
                WordOwnedEdits.PrepareBodyEdit(model);
                model.NoteBodyFieldAdded();
                model.MarkChanged();
            }
        }

        /// <summary>Whether a control stands around whole paragraphs instead of inside one.</summary>
        internal static bool IsBlockNode(OfficeXmlNode control) {
            for (OfficeXmlNode parent = control.Parent; parent.Exists; parent = parent.Parent) {
                if (parent.IsW("p")) return false;
                if (parent.IsW("tc") || parent.IsW("txbxContent")) return true;
            }
            return true;
        }

        private static OfficeXmlNode GetRun(OfficeXmlNode node, bool block, bool create) {
            OfficeXmlNode content = Child(node, "sdtContent", create);
            if (block) {
                // A repeating section holds only items, so its text is that of the first item.
                OfficeXmlNode item = WordRepeatingSection.Items(content).FirstOrDefault(child => child.IsW("sdt"));
                if (item.Exists) content = Child(item, "sdtContent", create);
                content = Child(content, "p", create);
            }
            return Child(content, "r", create);
        }

        internal static OfficeXmlNode Child(OfficeXmlNode parent, string name, bool create) {
            OfficeXmlNode node = parent.WChild(name);
            return node.IsNone && create
                ? WordParagraph.InsertBeforeTerminalExtension(parent, parent.CreateElement(W, name))
                : node;
        }
    }
}
