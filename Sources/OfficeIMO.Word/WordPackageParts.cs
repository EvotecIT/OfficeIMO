using System.Collections;
using System.Text;
using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    /// <summary>
    /// The parts of a document's package, for markup the object model doesn't cover: list the parts, read and replace
    /// their XML or bytes, and add parts with a relationship. Content types stay consistent with the parts.
    /// </summary>
    /// <remarks>
    /// The main document, headers, footers, footnotes, endnotes, comments and charts are edited through the object
    /// model, so they can be read here but not replaced. Relationship parts and the content types catalog are kept by
    /// the package itself. Replacing styles, numbering, settings, the theme or the document properties is allowed;
    /// the document reads them again afterwards, so objects read from them before the replacement are out of date.
    /// </remarks>
    public sealed class WordPackageParts : IEnumerable<WordPackagePart> {
        private static readonly string[] StoryContentTypeSuffixes = {
            ".document.main+xml", ".template.main+xml", "document.macroEnabled.main+xml", "template.macroEnabledTemplate.main+xml",
            ".header+xml", ".footer+xml", ".footnotes+xml", ".endnotes+xml", ".comments+xml", ".drawingml.chart+xml"
        };

        private readonly WordDocument _document;

        internal WordPackageParts(WordDocument document) => _document = document;

        private WordPackageModel Model => _document._ownedModel ?? throw new ObjectDisposedException(nameof(WordDocument));

        /// <summary>The number of parts in the package, relationship parts and the content types catalog included.</summary>
        public int Count => Model.Package.PartNames.Count();

        /// <summary>Whether the package has a part at <paramref name="uri"/>, such as <c>/word/styles.xml</c>.</summary>
        public bool Contains(string uri) => uri != null && Model.Package.PartExists(uri);

        /// <summary>The part at <paramref name="uri"/>, such as <c>/word/styles.xml</c>.</summary>
        /// <exception cref="KeyNotFoundException">The package has no such part.</exception>
        public WordPackagePart this[string uri] {
            get {
                if (uri == null) throw new ArgumentNullException(nameof(uri));
                string name = Model.Package.GetPartName(uri) ?? throw new KeyNotFoundException("The package has no part '" + uri + "'.");
                return new WordPackagePart(this, name);
            }
        }

        /// <summary>The relationships of the package itself, such as the ones to the main document and the properties.</summary>
        public IReadOnlyList<WordPackageRelationship> Relationships => ReadRelationships(null);

        /// <summary>
        /// Adds a part and a relationship to it from <paramref name="sourceUri"/>, or from the package when it is null,
        /// and declares the part's content type.
        /// </summary>
        /// <param name="uri">The new part's name, starting with <c>/</c>, such as <c>/customXml/item5.xml</c>.</param>
        /// <param name="contentType">The part's content type.</param>
        /// <param name="content">The part's bytes. XML content is checked to be well formed.</param>
        /// <param name="relationshipType">The type of the relationship that points to the part.</param>
        /// <param name="sourceUri">The part the relationship belongs to, such as <c>/word/document.xml</c>; null for the package.</param>
        /// <returns>The relationship to the new part; its <see cref="WordPackageRelationship.Id"/> is what markup refers to.</returns>
        public WordPackageRelationship Add(string uri, string contentType, byte[] content, string relationshipType, string? sourceUri = null) {
            if (uri == null) throw new ArgumentNullException(nameof(uri));
            if (string.IsNullOrWhiteSpace(contentType)) throw new ArgumentException("A part needs a content type.", nameof(contentType));
            if (content == null) throw new ArgumentNullException(nameof(content));
            if (string.IsNullOrWhiteSpace(relationshipType)) throw new ArgumentException("A part needs a relationship type.", nameof(relationshipType));
            if (uri.Length < 2 || uri[0] != '/' || uri.EndsWith("/", StringComparison.Ordinal)) {
                throw new ArgumentException("A part name starts with '/' and names a file, such as '/customXml/item5.xml'.", nameof(uri));
            }
            if (IsPackageBookkeeping(uri)) throw new ArgumentException("Relationship parts and the content types catalog are kept by the package.", nameof(uri));
            WordPackageModel model = Model;
            EnsureWritable();
            if (model.Package.PartExists(uri)) throw new InvalidOperationException("The package already has the part '" + uri + "'.");
            string? source = null;
            if (sourceUri != null) {
                source = model.Package.GetPartName(sourceUri) ?? throw new KeyNotFoundException("The package has no part '" + sourceUri + "'.");
            }
            byte[] stored = IsXmlContentType(contentType) ? NormalizeXml(content) : (byte[])content.Clone();
            model.Package.CreateBinaryPart(uri, contentType, stored);
            string target = source == null ? uri.Substring(1) : OfficeOpcPartNames.GetRelativeTarget(source, uri);
            string id = model.Package.AddRelationship(source, relationshipType, target);
            model.MarkChanged();
            return new WordPackageRelationship(id, relationshipType, target, isExternal: false, uri);
        }

        /// <inheritdoc />
        public IEnumerator<WordPackagePart> GetEnumerator() {
            foreach (string name in Model.Package.PartNames.ToList()) yield return new WordPackagePart(this, name);
        }

        IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

        internal string? ContentTypeOf(string name) => Model.Package.GetContentType(name);

        internal byte[] ReadBytes(string name) {
            WordPackageModel model = Model;
            EnsureExists(name);
            _document.WriteDeferredPartContent(model.Package.GetContentType(name));
            return model.Package.ReadPartBytes(name);
        }

        internal void Replace(string name, byte[] content, bool xml) {
            WordPackageModel model = Model;
            EnsureExists(name);
            if (IsPackageBookkeeping(name)) throw new InvalidOperationException("Relationship parts and the content types catalog are kept by the package; add parts with WordPackageParts.Add.");
            string? contentType = model.Package.GetContentType(name);
            if (contentType != null && IsStoryContentType(contentType)) {
                throw new InvalidOperationException("The part '" + name + "' holds document content that the object model edits; change it through the document instead.");
            }
            EnsureWritable();
            byte[] stored = xml || contentType != null && IsXmlContentType(contentType) ? NormalizeXml(content) : (byte[])content.Clone();
            model.Package.ReplacePart(name, stored, stored.Length);
            model.MarkChanged();
            _document.ForgetPartReads(name, contentType);
        }

        internal IReadOnlyList<WordPackageRelationship> ReadRelationships(string? source) {
            var relationships = new List<WordPackageRelationship>();
            foreach (OfficeOpcRelationship relationship in Model.Package.ReadRelationships(source)) {
                relationships.Add(new WordPackageRelationship(relationship.Id, relationship.Type, relationship.Target,
                    relationship.IsExternal, relationship.TargetPartName));
            }
            return relationships;
        }

        private void EnsureExists(string name) {
            if (!Model.Package.PartExists(name)) throw new KeyNotFoundException("The package has no part '" + name + "'.");
        }

        private void EnsureWritable() {
            if (_document.IsOwnedReadOnly) throw new InvalidOperationException("The document was opened read-only.");
        }

        private static bool IsPackageBookkeeping(string name) =>
            name.EndsWith(".rels", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(name, "/[Content_Types].xml", StringComparison.OrdinalIgnoreCase);

        private static bool IsStoryContentType(string contentType) {
            foreach (string suffix in StoryContentTypeSuffixes) {
                if (contentType.EndsWith(suffix, StringComparison.OrdinalIgnoreCase)) return true;
            }
            return false;
        }

        private static bool IsXmlContentType(string contentType) =>
            contentType.EndsWith("+xml", StringComparison.OrdinalIgnoreCase) ||
            contentType.EndsWith("/xml", StringComparison.OrdinalIgnoreCase);

        // Checks that the markup is well formed and stores it as UTF-8, whatever encoding it declared.
        internal static byte[] NormalizeXml(byte[] content) {
            using var input = new MemoryStream(content, writable: false);
            using XmlReader reader = XmlReader.Create(input, XmlSettings);
            return Rewrite(reader);
        }

        internal static byte[] NormalizeXml(string xml) {
            using var input = new StringReader(xml);
            using XmlReader reader = XmlReader.Create(input, XmlSettings);
            return Rewrite(reader);
        }

        private static readonly XmlReaderSettings XmlSettings = new() { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null };

        private static byte[] Rewrite(XmlReader reader) {
            using var output = new MemoryStream();
            using (XmlWriter writer = XmlWriter.Create(output, new XmlWriterSettings { Encoding = new UTF8Encoding(false), CloseOutput = false })) {
                writer.WriteStartDocument(standalone: true);
                bool hasRoot = false;
                reader.Read();
                while (!reader.EOF) {
                    if (reader.NodeType is XmlNodeType.XmlDeclaration or XmlNodeType.Whitespace) {
                        reader.Read();
                        continue;
                    }
                    hasRoot |= reader.NodeType == XmlNodeType.Element;
                    // WriteNode moves the reader past the node it writes.
                    writer.WriteNode(reader, defattr: false);
                }
                if (!hasRoot) throw new XmlException("The part has no root element.");
            }
            return output.ToArray();
        }
    }

    /// <summary>One part of a document's package. Get it from <see cref="WordDocument.PackageParts"/>.</summary>
    public sealed class WordPackagePart {
        private readonly WordPackageParts _parts;

        internal WordPackagePart(WordPackageParts parts, string uri) {
            _parts = parts;
            Uri = uri;
        }

        /// <summary>The part's name in the package, such as <c>/word/styles.xml</c>.</summary>
        public string Uri { get; }

        /// <summary>The part's content type, or an empty string when the package declares none.</summary>
        public string ContentType => _parts.ContentTypeOf(Uri) ?? string.Empty;

        /// <summary>The part's relationships to other parts and to external targets.</summary>
        public IReadOnlyList<WordPackageRelationship> Relationships => _parts.ReadRelationships(Uri);

        /// <summary>The part's bytes as the document would save them now.</summary>
        public byte[] ReadBytes() => _parts.ReadBytes(Uri);

        /// <summary>The part's markup as the document would save it now.</summary>
        public string ReadXml() {
            byte[] bytes = ReadBytes();
            using var reader = new StreamReader(new MemoryStream(bytes, writable: false), DeclaredEncoding(bytes), detectEncodingFromByteOrderMarks: true);
            return reader.ReadToEnd();
        }

        // The encoding the XML itself declares or implies (a byte order mark, UTF-16 without one, or the encoding
        // declaration), read without processing any DTD; UTF-8 when the markup doesn't say.
        private static Encoding DeclaredEncoding(byte[] bytes) {
            try {
                using var reader = new XmlTextReader(new MemoryStream(bytes, writable: false)) {
                    DtdProcessing = DtdProcessing.Prohibit,
                    XmlResolver = null
                };
                reader.Read();
                return reader.Encoding ?? Encoding.UTF8;
            } catch (XmlException) {
                return Encoding.UTF8;
            }
        }

        /// <summary>Replaces the part's markup. The content type stays as it is.</summary>
        /// <param name="xml">Well-formed XML; it is stored as UTF-8.</param>
        /// <exception cref="XmlException"><paramref name="xml"/> isn't well formed.</exception>
        /// <exception cref="InvalidOperationException">The part is one the object model edits; see <see cref="WordPackageParts"/>.</exception>
        public void ReplaceXml(string xml) {
            if (xml == null) throw new ArgumentNullException(nameof(xml));
            _parts.Replace(Uri, WordPackageParts.NormalizeXml(xml), xml: false);
        }

        /// <summary>Replaces the part's bytes, such as an image's. The content type stays as it is.</summary>
        /// <exception cref="InvalidOperationException">The part is one the object model edits; see <see cref="WordPackageParts"/>.</exception>
        public void ReplaceBytes(byte[] content) {
            if (content == null) throw new ArgumentNullException(nameof(content));
            _parts.Replace(Uri, content, xml: false);
        }

        /// <inheritdoc />
        public override string ToString() => Uri;
    }

    /// <summary>A relationship from the package or from a part.</summary>
    public sealed class WordPackageRelationship {
        internal WordPackageRelationship(string id, string type, string target, bool isExternal, string? targetUri) {
            Id = id;
            Type = type;
            Target = target;
            IsExternal = isExternal;
            TargetUri = targetUri;
        }

        /// <summary>The relationship id that markup refers to, such as <c>rId5</c>.</summary>
        public string Id { get; }

        /// <summary>The relationship type.</summary>
        public string Type { get; }

        /// <summary>The target as written in the relationship.</summary>
        public string Target { get; }

        /// <summary>Whether the target is outside the package, such as a hyperlink.</summary>
        public bool IsExternal { get; }

        /// <summary>The name of the target part, or null for an external target.</summary>
        public string? TargetUri { get; }

        /// <inheritdoc />
        public override string ToString() => Id + " -> " + Target;
    }
}
