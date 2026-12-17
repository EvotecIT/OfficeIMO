using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    /// <summary>
    /// A custom XML data part stored with the document (<c>/customXml/itemN.xml</c>) together with its properties part, which
    /// carries the store item identifier that content control bindings refer to.
    /// </summary>
    /// <remarks>
    /// Add one with <see cref="WordDocument.AddCustomXmlPart(string)"/>, find one with <see cref="WordDocument.GetCustomXmlPart(string)"/>,
    /// and bind a content control to one of its nodes with <see cref="WordStructuredDocumentTag.Bind"/>.
    /// </remarks>
    [PowerForge.Fluent.Fluent]
    public sealed class WordCustomXmlPart {
        internal static readonly XNamespace DataStore = "http://schemas.openxmlformats.org/officeDocument/2006/customXml";
        private readonly WordDocument _document;
        private readonly string _partName;

        internal WordCustomXmlPart(WordDocument document, string partName) {
            _document = document;
            _partName = partName;
        }

        private WordPartView Part => WordPackageView.For(_document).Main?.Parts(WordPackageView.CustomXmlRelationshipType)
            .FirstOrDefault(part => part.PartName == _partName)
            ?? throw new InvalidOperationException("The custom XML part is no longer part of the document.");

        /// <summary>Gets the store item identifier, a GUID in braces, that bindings use to find the part.</summary>
        public string? StoreItemId => ReadStoreItemId(Part);

        /// <summary>Gets the namespace of the part's root element, or <see langword="null"/> when the root has none.</summary>
        public string? RootNamespace {
            get {
                string ns = Load(Part).Root?.Name.NamespaceName ?? string.Empty;
                return ns.Length == 0 ? null : ns;
            }
        }

        /// <summary>Gets the schema namespaces the properties part lists for the data.</summary>
        public IReadOnlyList<string> SchemaReferences {
            get {
                WordPartView? properties = Part.FirstPart(WordPackageView.CustomXmlPropertiesRelationshipType);
                if (properties == null) return Array.Empty<string>();
                return Load(properties).Root?.Element(DataStore + "schemaRefs")?.Elements(DataStore + "schemaRef")
                    .Select(reference => (string?)reference.Attribute(DataStore + "uri"))
                    .Where(uri => !string.IsNullOrEmpty(uri)).Select(uri => uri!).ToList() ?? new List<string>();
            }
        }

        /// <summary>
        /// Gets or sets the XML of the part. Setting it updates every content control bound to the document's custom XML,
        /// so the controls show the new values.
        /// </summary>
        /// <exception cref="XmlException">The value is not well-formed XML.</exception>
        public string Xml {
            get => Load(Part).ToString(SaveOptions.DisableFormatting);
            set {
                ArgumentNullException.ThrowIfNull(value);
                if (_document.IsDisposed) throw new ObjectDisposedException(nameof(WordDocument));
                XDocument xml = XDocument.Parse(value, LoadOptions.PreserveWhitespace);
                Part.ReplaceContent(Write(xml));
                WordMailMerge.RefreshContentControlDataBindings(_document);
            }
        }

        internal static string? ReadStoreItemId(WordPartView part) {
            WordPartView? properties = part.FirstPart(WordPackageView.CustomXmlPropertiesRelationshipType);
            if (properties == null) return null;
            try {
                return (string?)Load(properties).Root?.Attribute(DataStore + "itemID");
            } catch (XmlException) {
                return null;
            }
        }

        internal static XDocument Load(WordPartView part) {
            using Stream stream = part.OpenRead();
            using XmlReader reader = XmlReader.Create(stream, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null });
            return XDocument.Load(reader, LoadOptions.PreserveWhitespace);
        }

        internal static byte[] Write(XDocument document) {
            using var stream = new MemoryStream();
            document.Save(stream, SaveOptions.DisableFormatting);
            return stream.ToArray();
        }

        internal static List<WordCustomXmlPart> Collect(WordDocument document) =>
            WordPackageView.For(document).Main?.Parts(WordPackageView.CustomXmlRelationshipType)
                .Select(part => new WordCustomXmlPart(document, part.PartName)).ToList() ?? new List<WordCustomXmlPart>();

        internal static WordCustomXmlPart Add(WordDocument document, string xml) {
            ArgumentNullException.ThrowIfNull(xml);
            if (document.IsDisposed) throw new ObjectDisposedException(nameof(WordDocument));
            XDocument data = XDocument.Parse(xml, LoadOptions.PreserveWhitespace);
            if (data.Root == null) throw new ArgumentException("The XML has no root element.", nameof(xml));
            WordPartView main = WordPackageView.For(document).Main
                ?? throw new InvalidOperationException("The document has no main part.");
            string storeItemId = "{" + Guid.NewGuid().ToString().ToUpperInvariant() + "}";
            var schemaReferences = new XElement(DataStore + "schemaRefs");
            if (data.Root.Name.NamespaceName.Length > 0) {
                schemaReferences.Add(new XElement(DataStore + "schemaRef", new XAttribute(DataStore + "uri", data.Root.Name.NamespaceName)));
            }
            var properties = new XDocument(new XDeclaration("1.0", "UTF-8", "no"),
                new XElement(DataStore + "datastoreItem",
                    new XAttribute(XNamespace.Xmlns + "ds", DataStore.NamespaceName),
                    new XAttribute(DataStore + "itemID", storeItemId),
                    schemaReferences));
            WordPartView part = main.AddCustomXmlPart(Write(data), Write(properties));
            return new WordCustomXmlPart(document, part.PartName);
        }
    }
}
