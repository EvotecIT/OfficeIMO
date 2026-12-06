using OfficeIMO.Word.OpenXml;
using System.Xml;
using System.Xml.Linq;

namespace OfficeIMO.Word {
    /// <summary>
    /// Manages the cover page properties custom XML part used by Word's built-in
    /// cover page templates (store item ID: {55AF091B-3C7A-41E3-B477-F2FDAA23CFDA}).
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class WordCoverPageProperties {
        private const string CoverPagePropsNamespace = "http://schemas.microsoft.com/office/2006/coverPageProps";
        internal const string CoverPagePropsStoreItemId = "{55AF091B-3C7A-41E3-B477-F2FDAA23CFDA}";

        private static readonly XNamespace DataStoreNs = "http://schemas.openxmlformats.org/officeDocument/2006/customXml";
        private static readonly XNamespace CoverPagePropsNs = CoverPagePropsNamespace;
        private readonly WordDocument _document;

        /// <summary>
        /// Initializes a new instance for the provided document.
        /// </summary>
        /// <param name="document">Document that owns the cover page properties.</param>
        public WordCoverPageProperties(WordDocument document) {
            _document = document ?? throw new ArgumentNullException(nameof(document));
        }

        /// <summary>
        /// Gets or sets the publish date used by cover page templates that bind to PublishDate.
        /// </summary>
        public string PublishDate {
            get => Get("PublishDate") ?? string.Empty;
            set => Set("PublishDate", value);
        }

        /// <summary>
        /// Gets or sets the abstract used by cover page templates that bind to Abstract.
        /// </summary>
        public string Abstract {
            get => Get("Abstract") ?? string.Empty;
            set => Set("Abstract", value);
        }

        /// <summary>
        /// Gets or sets the company address used by cover page templates that bind to CompanyAddress.
        /// </summary>
        public string CompanyAddress {
            get => Get("CompanyAddress") ?? string.Empty;
            set => Set("CompanyAddress", value);
        }

        /// <summary>
        /// Gets or sets the company email used by cover page templates that bind to CompanyEmail.
        /// </summary>
        public string CompanyEmail {
            get => Get("CompanyEmail") ?? string.Empty;
            set => Set("CompanyEmail", value);
        }

        /// <summary>
        /// Retrieves a cover page property value by element name.
        /// </summary>
        /// <param name="name">Element name within the coverPageProps namespace.</param>
        /// <returns>The stored value when present; otherwise <c>null</c>.</returns>
        public string? Get(string name) {
            if (string.IsNullOrWhiteSpace(name)) {
                return null;
            }

            var binding = FindCoverPageData();
            if (binding == null) return null;
            return EnsureRoot(LoadCoverPageData(binding.Value.Data)).Element(CoverPagePropsNs + name)?.Value;
        }

        /// <summary>
        /// Sets a cover page property value by element name, creating the custom XML part when required.
        /// </summary>
        /// <param name="name">Element name within the coverPageProps namespace.</param>
        /// <param name="value">Value to store.</param>
        public void Set(string name, string? value) {
            ArgumentException.ThrowIfNullOrWhiteSpace(name);

            if (_document.FileOpenAccess == FileAccess.Read) throw new InvalidOperationException("A read-only document cannot edit cover page properties.");
            WordPartView main = WordPackageView.For(_document).Main ?? throw new InvalidOperationException("Main document part is missing.");
            var binding = FindCoverPageData(main);
            XDocument data = binding.HasValue ? LoadCoverPageData(binding.Value.Data) : CreateCoverPageData();
            EnsureRoot(data).SetElementValue(CoverPagePropsNs + name, value ?? string.Empty);

            if (binding is { } existing) {
                XElement store = existing.Metadata.Root!;
                if (EnsureCoverPageSchema(store)) existing.Properties.ReplaceContent(WriteXml(existing.Metadata));
                existing.Data.ReplaceContent(WriteXml(data));
            } else {
                var store = new XElement(DataStoreNs + "datastoreItem",
                    new XAttribute(XNamespace.Xmlns + "ds", DataStoreNs.NamespaceName),
                    new XAttribute(DataStoreNs + "itemID", CoverPagePropsStoreItemId));
                EnsureCoverPageSchema(store);
                main.AddCoverPageDataPart(WriteXml(data), WriteXml(new XDocument(store)));
            }

            // Encourage Word to refresh data-bound cover controls when it opens the document.
            _document.Settings.UpdateFieldsOnOpen = true;
        }

        private (WordPartView Data, WordPartView Properties, XDocument Metadata)? FindCoverPageData(WordPartView? main = null) {
            main ??= WordPackageView.For(_document).Main;
            if (main == null) return null;
            foreach (WordPartView part in main.Parts(WordPackageView.CustomXmlRelationshipType)) {
                WordPartView? properties = part.FirstPart(WordPackageView.CustomXmlPropertiesRelationshipType);
                if (properties == null) continue;
                XDocument metadata = ReadXml(properties);
                if (metadata.Root is { } root && root.Name == DataStoreNs + "datastoreItem" &&
                    string.Equals((string?)root.Attribute(DataStoreNs + "itemID"), CoverPagePropsStoreItemId, StringComparison.OrdinalIgnoreCase)) {
                    return (part, properties, metadata);
                }
            }
            return null;
        }

        private static bool EnsureCoverPageSchema(XElement store) {
            XElement? references = store.Element(DataStoreNs + "schemaRefs");
            if (references == null) {
                references = new XElement(DataStoreNs + "schemaRefs");
                store.Add(references);
            }
            if (references.Elements(DataStoreNs + "schemaRef").Any(reference =>
                string.Equals((string?)reference.Attribute(DataStoreNs + "uri"), CoverPagePropsNamespace, StringComparison.OrdinalIgnoreCase))) return false;
            references.Add(new XElement(DataStoreNs + "schemaRef", new XAttribute(DataStoreNs + "uri", CoverPagePropsNamespace)));
            return true;
        }

        private static XDocument CreateCoverPageData() => new(new XElement(CoverPagePropsNs + "CoverPageProperties"));

        private static XDocument LoadCoverPageData(WordPartView part) {
            try {
                return ReadXml(part);
            } catch (XmlException) {
                return CreateCoverPageData();
            }
        }

        private static XDocument ReadXml(WordPartView part) {
            using Stream stream = part.OpenRead();
            using XmlReader reader = XmlReader.Create(stream, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null });
            return XDocument.Load(reader, LoadOptions.PreserveWhitespace);
        }

        private static byte[] WriteXml(XDocument document) {
            using var stream = new MemoryStream();
            document.Save(stream);
            return stream.ToArray();
        }

        private static XElement EnsureRoot(XDocument document) {
            if (document.Root == null) {
                document.Add(new XElement(CoverPagePropsNs + "CoverPageProperties"));
            }

            if (document.Root!.Name != CoverPagePropsNs + "CoverPageProperties") {
                var newRoot = new XElement(CoverPagePropsNs + "CoverPageProperties");
                newRoot.Add(document.Root.Nodes());
                document.Root.ReplaceWith(newRoot);
            }

            return document.Root!;
        }
    }
}
