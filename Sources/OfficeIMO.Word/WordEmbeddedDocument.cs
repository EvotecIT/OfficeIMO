using OfficeIMO.Core.Internal;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    /// <summary>
    /// Represents an embedded document within a <see cref="WordDocument"/>.
    /// </summary>
    public sealed class WordEmbeddedDocument : WordElement {
        private readonly string _id;
        private readonly OfficeXmlNode _altChunk;
        private readonly WordDocument _document;

        /// <summary>
        /// Gets the content type of the embedded document.
        /// </summary>
        public string ContentType { get; }

        /// <summary>
        /// Retrieves the HTML markup of the embedded document when available.
        /// </summary>
        /// <returns>HTML content or <c>null</c> if the embedded document is not HTML.</returns>
        public string? GetHtml() {
            if (!string.Equals(ContentType, "text/html", StringComparison.OrdinalIgnoreCase)) {
                return null;
            }

            using (var stream = OpenRead())
            using (var reader = new StreamReader(stream, Encoding.UTF8, detectEncodingFromByteOrderMarks: true)) {
                return reader.ReadToEnd();
            }
        }

        /// <summary>Asynchronously retrieves the HTML markup of the embedded document when available.</summary>
        public async Task<string?> GetHtmlAsync(CancellationToken cancellationToken = default) {
            if (!string.Equals(ContentType, "text/html", StringComparison.OrdinalIgnoreCase)) {
                return null;
            }

            cancellationToken.ThrowIfCancellationRequested();
            using var stream = OpenRead();
            using var reader = new StreamReader(stream, Encoding.UTF8, detectEncodingFromByteOrderMarks: true);
            string html = await reader.ReadToEndAsync().ConfigureAwait(false);
            cancellationToken.ThrowIfCancellationRequested();
            return html;
        }

        /// <summary>Opens a readable stream for the embedded document payload.</summary>
        public Stream OpenRead() => ResolvePart(_document, _document.ReadRetainedNode(_altChunk), _id).OpenRead();

        /// <summary>Returns a copy of the embedded document payload.</summary>
        public byte[] ToBytes() {
            using Stream stream = OpenRead();
            return OfficeStreamReader.ReadAllBytes(stream);
        }

        /// <summary>Saves the embedded document to a file.</summary>
        /// <param name="path">Target file path.</param>
        /// <returns>The save report.</returns>
        public OfficeConversionReport Save(string path) {
            var saved = new OfficeSaveReport(ReportFormat);
            OfficeFileCommit.WriteAllBytes(path, ToBytes());
            return saved.ToPath(path, 1);
        }

        /// <summary>Saves the embedded document to a caller-owned stream.</summary>
        /// <returns>The save report.</returns>
        public OfficeConversionReport Save(Stream stream) {
            var saved = new OfficeSaveReport(ReportFormat);
            OfficeStreamWriter.WriteAllBytes(stream, ToBytes());
            return saved.ToStream(ReportFormat, 1);
        }

        /// <summary>Saves the embedded document to a file asynchronously.</summary>
        /// <returns>The save report.</returns>
#pragma warning disable RS0026 // Overloads differ by the required destination type; optional parameters stay last.
        public async Task<OfficeConversionReport> SaveAsync(string path, CancellationToken cancellationToken = default) {
#pragma warning restore RS0026
            var saved = new OfficeSaveReport(ReportFormat);
            using Stream source = OpenRead();
            byte[] bytes = await OfficeStreamReader.ReadAllBytesAsync(source, cancellationToken).ConfigureAwait(false);
            await OfficeFileCommit.WriteAllBytesAsync(path, bytes, cancellationToken: cancellationToken).ConfigureAwait(false);
            return saved.ToPath(path, 1);
        }

        /// <summary>Saves the embedded document to a caller-owned stream asynchronously.</summary>
        /// <returns>The save report.</returns>
#pragma warning disable RS0026 // Overloads differ by the required destination type; optional parameters stay last.
        public async Task<OfficeConversionReport> SaveAsync(Stream stream, CancellationToken cancellationToken = default) {
#pragma warning restore RS0026
            var saved = new OfficeSaveReport(ReportFormat);
            using Stream source = OpenRead();
            byte[] bytes = await OfficeStreamReader.ReadAllBytesAsync(source, cancellationToken).ConfigureAwait(false);
            await OfficeStreamWriter.WriteAllBytesAsync(stream, bytes, cancellationToken).ConfigureAwait(false);
            return saved.ToStream(ReportFormat, 1);
        }

        private const string ReportFormat = "Embedded document";


        /// <summary>
        /// Removes the embedded document from the parent <see cref="WordDocument"/>.
        /// </summary>
        public void Remove() => _document.RemoveContentWithOwnedParts(_document.ReadRetainedNode(_altChunk), keepLeadingMarkup: true);

        /// <summary>
        /// Initializes a new instance of the <see cref="WordEmbeddedDocument"/> class
        /// based on an existing <c>w:altChunk</c> element.
        /// </summary>
        /// <param name="wordDocument">Parent <see cref="WordDocument"/>.</param>
        /// <param name="altChunk">AltChunk that defines the embedded content.</param>
        internal WordEmbeddedDocument(WordDocument wordDocument, OfficeXmlNode altChunk) {
            _document = wordDocument;
            _altChunk = wordDocument.TrackRetainedNode(altChunk);

            string? chunkId = altChunk.Attribute(WordXml.R, "id");
            if (string.IsNullOrWhiteSpace(chunkId)) {
                throw new OfficeInvalidFileException(OfficeLimitOwners.Word, "An embedded document (altChunk) does not name its part.");
            }

            _id = chunkId!;

            ContentType = ResolvePart(wordDocument, altChunk, _id).ContentType!;
        }

        /// <summary>
        /// Initializes a new instance of the <see cref="WordEmbeddedDocument"/> class
        /// using the specified file or HTML fragment.
        /// </summary>
        /// <param name="wordDocument">Parent <see cref="WordDocument"/>.</param>
        /// <param name="fileNameOrContent">File path or HTML content to embed.</param>
        /// <param name="alternativeFormatImportPartType">Explicit part type or <c>null</c> to infer from the file extension.</param>
        /// <param name="htmlFragment">When <c>true</c>, <paramref name="fileNameOrContent"/> is treated as HTML markup rather than a file path.</param>
        internal WordEmbeddedDocument(WordDocument wordDocument, string fileNameOrContent, WordAlternativeFormatImportPartType? alternativeFormatImportPartType, bool htmlFragment) {
            ArgumentNullException.ThrowIfNull(wordDocument);
            ArgumentException.ThrowIfNullOrWhiteSpace(fileNameOrContent);

            WordAlternativeFormatImportPartType partType;
            if (alternativeFormatImportPartType == null) {
                FileInfo fileInfo = new FileInfo(fileNameOrContent);
                string extension = fileInfo.Extension;
                if (extension.Equals(".rtf", StringComparison.OrdinalIgnoreCase)) {
                    partType = WordAlternativeFormatImportPartType.Rtf;
                } else if (extension.Equals(".html", StringComparison.OrdinalIgnoreCase) || extension.Equals(".htm", StringComparison.OrdinalIgnoreCase)) {
                    partType = WordAlternativeFormatImportPartType.Html;
                } else if (extension.Equals(".log", StringComparison.OrdinalIgnoreCase) || extension.Equals(".txt", StringComparison.OrdinalIgnoreCase)) {
                    partType = WordAlternativeFormatImportPartType.TextPlain;
                } else {
                    throw new InvalidOperationException("Only RTF and HTML files are supported for now :-)");
                }
            } else {
                partType = alternativeFormatImportPartType.Value;
            }

            // If it's a fragment, we don't need to read the file.
            string documentContent = htmlFragment
                ? fileNameOrContent
                : File.ReadAllText(fileNameOrContent, Encoding.UTF8);
            _document = wordDocument;
            WordPartView main = GetMainPart(wordDocument);
            OfficeXmlNode body = main.RootNamed(WordXml.W, "document").WChild("body");
            if (body.IsNone) throw new InvalidOperationException("The document does not contain a body element.");
            if (wordDocument._ownedModel is { } model) WordOwnedEdits.PrepareBodyEdit(model);
            OfficeXmlNode anchor = CreateAnchor(wordDocument, main, body, documentContent, partType, out _id);
            try {
                _altChunk = wordDocument.TrackRetainedNode(body.InsertBefore(anchor, WordDocument.GetBodyInsertionBoundary(body)));
                ContentType = main.GetPartById(_id)!.ContentType!;
            } catch {
                if (anchor.Parent.Exists) anchor.Remove();
                main.DiscardAlternativeFormatPart(_id);
                throw;
            }
        }

        internal static OfficeXmlNode CreateAnchor(WordDocument document, WordPartView main, OfficeXmlNode owner, string content,
            WordAlternativeFormatImportPartType type, out string id) {
            string normalized = EmbeddedFragmentContentNormalizer.Normalize(document, main, content, type);
            OfficeXmlNode anchor = owner.CreateElement(WordXml.W, "altChunk");
            id = main.AddAlternativeFormatPart(type, Encoding.UTF8.GetBytes(normalized));
            anchor.SetAttribute(WordXml.R, "id", id);
            return anchor;
        }

        private static WordPartView ResolvePart(WordDocument document, OfficeXmlNode chunk, string id) {
            WordPartView? owner = WordPackageView.PartContaining(document, chunk);
            if (owner?.PartRelationshipType(id) == WordPackageView.AlternativeFormatRelationshipType)
                return owner.GetPartById(id)!;

            WordPartView main = GetMainPart(document);
            if (main.PartRelationshipType(id) == WordPackageView.AlternativeFormatRelationshipType)
                return main.GetPartById(id)!;

            throw new OfficeInvalidFileException(OfficeLimitOwners.Word, $"The part '{id}' of an embedded document (altChunk) is missing.");
        }

        internal static WordPartView GetMainPart(WordDocument document) => WordPackageView.For(document).Main
            ?? throw new InvalidOperationException("The Word document is not associated with a main document part.");
    }
}
