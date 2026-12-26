using System.Globalization;
using OfficeIMO.Core.Internal;
using AngleSharp.Dom;
using AngleSharp.Html;
using OfficeIMO.Html;

namespace OfficeIMO.Word.Html {
    internal partial class WordToHtmlConverter {
        // Word imports an embedded document through w:altChunk when it opens the file. A chunk can itself
        // hold chunks, so nested Word chunks stop at this depth.
        private const int MaxAltChunkDepth = 8;

        private const string WordChunkContentTypePrefix = "application/vnd.openxmlformats-officedocument.wordprocessingml.";

        private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<IDocument, AltChunkState> AltChunkStates =
            new System.Runtime.CompilerServices.ConditionalWeakTable<IDocument, AltChunkState>();

        private static readonly HashSet<string> AltChunkIdReferenceAttributes = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
            "for", "headers", "aria-describedby", "aria-labelledby", "aria-controls", "aria-owns", "aria-details", "list", "form"
        };

        // A local url(#id) reference in an inline style or an SVG presentation attribute (fill, filter, clip-path, mask).
        private static readonly System.Text.RegularExpressions.Regex AltChunkLocalUrlReference = new System.Text.RegularExpressions.Regex(
            "url\\(\\s*(?<quote>['\"]?)#(?<id>[^'\")\\s]+)\\k<quote>\\s*\\)",
            System.Text.RegularExpressions.RegexOptions.IgnoreCase | System.Text.RegularExpressions.RegexOptions.CultureInvariant);

        private sealed class AltChunkState {
            internal int Count;
        }

        /// <summary>
        /// Writes the content of an embedded document (<c>w:altChunk</c>) as Word shows it after import:
        /// HTML is parsed into the page without its scripts or stylesheet, plain text becomes one paragraph a
        /// line, and a Word document is converted with the same options. Other formats are reported.
        /// </summary>
        private IElement? CreateAltChunkElement(IDocument htmlDoc, WordEmbeddedDocument chunk, WordHtmlExportOptions options,
            ref long embeddedImageBytes, CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            using var assets = new OfficeConversionAssets(cancellationToken);
            int chunkNumber = ++AltChunkStates.GetOrCreateValue(htmlDoc).Count;
            long remainingBefore = GetRemainingOutputCharacters(htmlDoc);
            IElement? wrapper = BuildAltChunkElement(htmlDoc, chunk, options, chunkNumber, ref embeddedImageBytes, cancellationToken);
            // What the chunk reserved while it was built is replaced by the measured size of what is written, and
            // released when nothing is.
            ReleaseOutputCharacters(htmlDoc, remainingBefore - GetRemainingOutputCharacters(htmlDoc));
            if (wrapper == null) return null;

            ScopeAltChunkIds(wrapper, "word-chunk-" + chunkNumber.ToString(CultureInfo.InvariantCulture) + "-");
            using var countingWriter = new CountingHtmlWriter();
            wrapper.ToHtml(countingWriter, HtmlMarkupFormatter.Instance);
            ReserveOutputCharacters(htmlDoc, countingWriter.CharacterCount,
                "An embedded document cannot fit within the configured HTML output-character limit.", "AltChunk");
            assets.Complete(options.FileConflict);
            return wrapper;
        }

        private IElement? BuildAltChunkElement(IDocument htmlDoc, WordEmbeddedDocument chunk, WordHtmlExportOptions options, int chunkNumber,
            ref long embeddedImageBytes, CancellationToken cancellationToken) {
            string contentType = (chunk.ContentType ?? string.Empty).Trim();
            // The wrapper is counted with the rest of the chunk once it is written, so a chunk left out costs nothing.
            IElement wrapper = htmlDoc.CreateElement("div");
            wrapper.SetAttribute("class", "word-alt-chunk");
            try {
                if (contentType.Equals("text/html", StringComparison.OrdinalIgnoreCase)
                    || contentType.Equals("application/xhtml+xml", StringComparison.OrdinalIgnoreCase)) {
                    // Word reads the chunk's own charset declaration, so a chunk saved in a legacy code page keeps its letters.
                    using var stream = ReadChunk(chunk, options, cancellationToken);
                    AppendAltChunkHtml(htmlDoc, wrapper, HtmlTextIO.Read(stream), options);
                    embeddedImageBytes = CountChunkImages(wrapper, options, embeddedImageBytes, cancellationToken);
                    return wrapper;
                }
                if (contentType.Equals("text/plain", StringComparison.OrdinalIgnoreCase)) {
                    using var stream = ReadChunk(chunk, options, cancellationToken);
                    using var reader = new StreamReader(stream, Encoding.UTF8, detectEncodingFromByteOrderMarks: true);
                    AppendAltChunkText(htmlDoc, wrapper, reader.ReadToEnd());
                    return wrapper;
                }
                if (contentType.StartsWith(WordChunkContentTypePrefix, StringComparison.OrdinalIgnoreCase)) {
                    return AppendAltChunkWordDocument(htmlDoc, wrapper, chunk, options, chunkNumber, ref embeddedImageBytes, cancellationToken)
                        ? wrapper
                        : null;
                }
                AddExportDiagnostic(options, "word-alt-chunk-not-converted",
                    "An embedded document of type '" + contentType + "' was left out: only HTML, plain text and Word chunks are converted.",
                    OfficeConversionLossKind.Omission);
                return null;
            } catch (Exception exception) when (exception is not OperationCanceledException && exception is not OfficeLimitExceededException) {
                AddExportDiagnostic(options, "word-alt-chunk-unreadable",
                    "An embedded document of type '" + contentType + "' could not be read and was left out: " + exception.Message,
                    OfficeConversionLossKind.Omission);
                return null;
            }
        }

        private static MemoryStream ReadChunk(WordEmbeddedDocument chunk, WordHtmlExportOptions options, CancellationToken token) {
            var budget = options.ChunkBudget;
            long limit = options.MaxTotalEmbeddedDocumentBytes;
            long remaining = limit - budget.Bytes;
            using Stream stream = chunk.OpenRead();
            try {
                byte[] bytes = OfficeStreamReader.ReadAllBytes(stream, token, Math.Max(1L, remaining));
                budget.Bytes = SaturatingAdd(budget.Bytes, bytes.LongLength);
                if (budget.Bytes > limit) ThrowChunkLimit();
                return new MemoryStream(bytes, writable: false);
            } catch (InvalidDataException ex) when (OfficeStreamReader.IsSizeLimitException(ex)) {
                ThrowChunkLimit();
                throw;
            }

            void ThrowChunkLimit() => ThrowExportLimitExceeded(options, "word-embedded-document-size-limit-exceeded",
                "Embedded documents exceed the aggregate HTML export input limit.", "AltChunk", SaturatingAdd(limit, 1), limit);
        }

        private static void AppendAltChunkText(IDocument htmlDoc, IElement wrapper, string text) {
            string normalized = text.Replace("\r\n", "\n").Replace('\r', '\n');
            if (normalized.EndsWith("\n", StringComparison.Ordinal)) normalized = normalized.Substring(0, normalized.Length - 1);
            foreach (string line in normalized.Split('\n')) {
                IElement paragraph = CreateOutputElement(htmlDoc, "p");
                if (line.Length == 0) paragraph.AppendChild(CreateOutputElement(htmlDoc, "br"));
                else paragraph.AppendChild(htmlDoc.CreateTextNode(line));
                wrapper.AppendChild(paragraph);
            }
        }

        // Count only retained inline images. Nested Word documents already account for their own images.
        private static long CountChunkImages(IElement wrapper, WordHtmlExportOptions options, long total, CancellationToken token) {
            foreach (IElement element in wrapper.QuerySelectorAll("*")) {
                token.ThrowIfCancellationRequested();
                foreach (IAttr attribute in element.Attributes) {
                    if (ActiveContentUrlAttributes.Contains(attribute.LocalName)) Count(attribute.Value);
                    else if (attribute.Value.IndexOf('(') >= 0) {
                        foreach (string url in HtmlResourcePipeline.ExtractCssImageSources(attribute.Value)) Count(url);
                    }
                }
            }
            return total;

            void Count(string url) {
                if (!HtmlImageDataUri.TryParse(url.Trim(), out var image)) return;
                // Unpadded or malformed base64 cannot be estimated exactly. Charge the encoded size instead.
                if (!image.TryEstimateDecodedByteCount(out long size)) size = Encoding.UTF8.GetByteCount(image.Data);
                if (size > options.MaxEmbeddedImageBytes)
                    ThrowExportLimitExceeded(options, "word-image-size-limit-exceeded", "An image in an embedded document exceeds the per-image HTML export limit.", "AltChunk", size, options.MaxEmbeddedImageBytes);
                total = SaturatingAdd(total, size);
                if (total > options.MaxTotalEmbeddedImageBytes)
                    ThrowExportLimitExceeded(options, "word-image-total-size-limit-exceeded", "Embedded images exceed the aggregate HTML export limit.", "AltChunk", total, options.MaxTotalEmbeddedImageBytes);
            }
        }

        private static void AppendAltChunkHtml(IDocument htmlDoc, IElement wrapper, string html, WordHtmlExportOptions options) {
            AppendAltChunkNodes(htmlDoc, wrapper,
                HtmlDocumentParser.CreateDepthLimitedParser(HtmlDocumentParser.DefaultMaximumDepth).ParseFragment(html, wrapper));
            SanitizeAltChunk(wrapper, options);
        }

        private static void AppendAltChunkNodes(IDocument htmlDoc, IElement wrapper, INodeList nodes) {
            foreach (INode node in nodes.ToArray()) {
                htmlDoc.Adopt(node);
                wrapper.AppendChild(node);
            }
        }

        private bool AppendAltChunkWordDocument(IDocument htmlDoc, IElement wrapper, WordEmbeddedDocument chunk, WordHtmlExportOptions options,
            int chunkNumber, ref long embeddedImageBytes, CancellationToken cancellationToken) {
            if (options.AltChunkDepth >= MaxAltChunkDepth) {
                AddExportDiagnostic(options, "word-alt-chunk-not-converted",
                    "An embedded Word document nested more than " + MaxAltChunkDepth.ToString(CultureInfo.InvariantCulture) + " levels deep was left out.",
                    OfficeConversionLossKind.Omission);
                return false;
            }

            using var stream = ReadChunk(chunk, options, cancellationToken);
            using WordDocument chunkDocument = WordDocument.Load(stream, options.ChunkBudget.LoadOptions, cancellationToken);
            WordHtmlExportOptions chunkOptions = options.Clone();
            chunkOptions.AltChunkDepth = options.AltChunkDepth + 1;
            chunkOptions.ChunkBudget = options.ChunkBudget;
            // A caller's resolver may upload data. It is scoped to images owned by the outer document.
            chunkOptions.ImageSourceResolver = null;
            chunkOptions.MaxOutputCharacters = Math.Max(1L, GetRemainingOutputCharacters(htmlDoc));
            // These belong to the parent document head and are already emitted there.
            chunkOptions.AdditionalMetaTags.Clear();
            chunkOptions.AdditionalLinkTags.Clear();
            chunkOptions.DocumentOutput.Shell = OfficeHtmlShell.Fragment;
            chunkOptions.DocumentOutput.DefaultStyles = OfficeHtmlStyleDelivery.None;
            chunkOptions.IncludeHeadersAndFooters = false;
            chunkOptions.IncludeSectionMetadata = false;
            chunkOptions.IncludeCustomProperties = false;
            chunkOptions.ImageFileNamePrefix = options.ImageFileNamePrefix + "-chunk" + chunkNumber.ToString(CultureInfo.InvariantCulture) + "-";
            // The chunk's images count toward the one aggregate image limit of the page they are written into.
            chunkOptions.EmbeddedImageBytes = embeddedImageBytes;
            string html = new WordToHtmlConverter().Convert(chunkDocument, chunkOptions, cancellationToken);
            embeddedImageBytes = chunkOptions.EmbeddedImageBytes;
            options.ConversionReport.AddRange(chunkOptions.ConversionReport);
            // The nested conversion already removed active content from the markup its document supplies.
            AppendAltChunkNodes(htmlDoc, wrapper, FragmentParser(htmlDoc).ParseFragment(html, wrapper));
            return true;
        }

        /// <summary>
        /// Removes what would run code, load another page or restyle the whole page from imported HTML, and
        /// reports what was removed.
        /// </summary>
        private static void SanitizeAltChunk(IElement wrapper, WordHtmlExportOptions options) {
            (bool removedActiveContent, bool removedStyles) = RemoveActiveContent(wrapper);
            if (removedActiveContent) {
                AddExportDiagnostic(options, "word-alt-chunk-active-content-removed",
                    "An embedded HTML document's scripts, forms, frames, embedded objects, event handlers or unsafe links were left out.",
                    OfficeConversionLossKind.Omission);
            }
            if (removedStyles) {
                AddExportDiagnostic(options, "word-alt-chunk-styles-dropped",
                    "An embedded HTML document's style sheets were left out, so its content keeps only its inline styles.",
                    OfficeConversionLossKind.Approximation);
            }
        }

        /// <summary>
        /// Gives every id in a chunk the chunk's prefix, and follows it in links and references inside the
        /// chunk, so a chunk's anchors and notes cannot collide with the document's own.
        /// </summary>
        private static void ScopeAltChunkIds(IElement wrapper, string prefix) {
            var ids = new HashSet<string>(StringComparer.Ordinal);
            foreach (IElement element in wrapper.QuerySelectorAll("[id]")) {
                string id = element.GetAttribute("id") ?? string.Empty;
                if (id.Length == 0) continue;
                ids.Add(id);
                element.SetAttribute("id", prefix + id);
            }
            if (ids.Count == 0) return;

            foreach (IElement element in wrapper.QuerySelectorAll("*")) {
                foreach (IAttr attribute in element.Attributes.ToArray()) {
                    string value = attribute.Value ?? string.Empty;
                    if (attribute.LocalName.Equals("id", StringComparison.OrdinalIgnoreCase)) continue;
                    if (attribute.LocalName.Equals("href", StringComparison.OrdinalIgnoreCase)) {
                        if (value.StartsWith("#", StringComparison.Ordinal) && ids.Contains(Uri.UnescapeDataString(value.Substring(1)))) {
                            element.SetAttribute(attribute.NamespaceUri, attribute.Name, "#" + prefix + value.Substring(1));
                        }
                    } else if (value.IndexOf("url(", StringComparison.OrdinalIgnoreCase) >= 0) {
                        string scoped = AltChunkLocalUrlReference.Replace(value, match => ids.Contains(match.Groups["id"].Value)
                            ? "url(" + match.Groups["quote"].Value + "#" + prefix + match.Groups["id"].Value + match.Groups["quote"].Value + ")"
                            : match.Value);
                        if (scoped != value) element.SetAttribute(attribute.NamespaceUri, attribute.Name, scoped);
                    } else if (AltChunkIdReferenceAttributes.Contains(attribute.LocalName)) {
                        string[] references = value.Split(new[] { ' ', '\t', '\r', '\n', '\f' }, StringSplitOptions.RemoveEmptyEntries);
                        if (references.Any(_ => ids.Contains(_))) {
                            element.SetAttribute(attribute.NamespaceUri, attribute.Name,
                                string.Join(" ", references.Select(_ => ids.Contains(_) ? prefix + _ : _)));
                        }
                    }
                }
            }
        }
    }
}
