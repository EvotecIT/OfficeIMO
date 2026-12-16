using System.Globalization;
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

        // Elements that run code, load other pages or style the whole page. An imported chunk keeps its
        // content, not its scripts or its stylesheet.
        private static readonly HashSet<string> AltChunkActiveElements = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
            "script", "noscript", "template", "iframe", "frame", "frameset", "object", "embed", "applet", "portal",
            "animate", "animatemotion", "animatetransform", "set", "handler", "listener"
        };

        private static readonly HashSet<string> AltChunkStyleElements = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
            "style", "link"
        };

        private static readonly HashSet<string> AltChunkDocumentElements = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
            "head", "title", "meta", "base"
        };

        private static readonly HashSet<string> AltChunkUrlAttributes = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
            "href", "src", "action", "formaction", "background", "poster", "cite", "data", "codebase", "dynsrc", "lowsrc", "ping"
        };

        private static readonly HashSet<string> AltChunkDroppedAttributes = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
            "srcset", "imagesrcset", "srcdoc"
        };

        private static readonly HashSet<string> AltChunkIdReferenceAttributes = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
            "for", "headers", "aria-describedby", "aria-labelledby", "aria-controls", "aria-owns", "aria-details", "list", "form"
        };

        private static readonly string[] AltChunkUnsafeStyleTokens = {
            "expression(", "javascript:", "vbscript:", "-moz-binding", "behavior:"
        };

        private sealed class AltChunkState {
            internal int Count;
        }

        /// <summary>
        /// Writes the content of an embedded document (<c>w:altChunk</c>) as Word shows it after import:
        /// HTML is parsed into the page without its scripts or stylesheet, plain text becomes one paragraph a
        /// line, and a Word document is converted with the same options. Other formats are reported.
        /// </summary>
        private IElement? CreateAltChunkElement(IDocument htmlDoc, WordEmbeddedDocument chunk, WordHtmlExportOptions options, CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            string contentType = (chunk.ContentType ?? string.Empty).Trim();
            int chunkNumber = ++AltChunkStates.GetOrCreateValue(htmlDoc).Count;
            string idPrefix = "word-chunk-" + chunkNumber.ToString(CultureInfo.InvariantCulture) + "-";
            IElement wrapper = CreateOutputElement(htmlDoc, "div");
            SetOutputAttribute(htmlDoc, wrapper, "class", "word-alt-chunk", "AltChunk");

            bool converted;
            try {
                if (contentType.Equals("text/html", StringComparison.OrdinalIgnoreCase)
                    || contentType.Equals("application/xhtml+xml", StringComparison.OrdinalIgnoreCase)) {
                    AppendAltChunkHtml(htmlDoc, wrapper, ReadAltChunkText(chunk), options, trusted: false);
                    converted = true;
                } else if (contentType.Equals("text/plain", StringComparison.OrdinalIgnoreCase)) {
                    AppendAltChunkText(htmlDoc, wrapper, ReadAltChunkText(chunk));
                    converted = true;
                } else if (contentType.StartsWith(WordChunkContentTypePrefix, StringComparison.OrdinalIgnoreCase)) {
                    converted = AppendAltChunkWordDocument(htmlDoc, wrapper, chunk, options, chunkNumber, cancellationToken);
                } else {
                    AddExportDiagnostic(options, "word-alt-chunk-not-converted",
                        "An embedded document of type '" + contentType + "' was left out: only HTML, plain text and Word chunks are converted.",
                        OfficeConversionLossKind.Omission);
                    return null;
                }
            } catch (Exception exception) when (exception is not OperationCanceledException && exception is not OfficeLimitExceededException) {
                AddExportDiagnostic(options, "word-alt-chunk-unreadable",
                    "An embedded document of type '" + contentType + "' could not be read and was left out: " + exception.Message,
                    OfficeConversionLossKind.Omission);
                return null;
            }
            if (!converted) return null;

            ScopeAltChunkIds(wrapper, idPrefix);
            using var countingWriter = new CountingHtmlWriter();
            wrapper.ToHtml(countingWriter, HtmlMarkupFormatter.Instance);
            ReserveOutputCharacters(htmlDoc, countingWriter.CharacterCount,
                "An embedded document cannot fit within the configured HTML output-character limit.", "AltChunk");
            return wrapper;
        }

        private static string ReadAltChunkText(WordEmbeddedDocument chunk) {
            using Stream stream = chunk.OpenRead();
            using var reader = new StreamReader(stream, Encoding.UTF8, detectEncodingFromByteOrderMarks: true);
            return reader.ReadToEnd();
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

        private static void AppendAltChunkHtml(IDocument htmlDoc, IElement wrapper, string html, WordHtmlExportOptions options, bool trusted) {
            INodeList nodes = FragmentParser(htmlDoc).ParseFragment(html, wrapper);
            foreach (INode node in nodes.ToArray()) {
                htmlDoc.Adopt(node);
                wrapper.AppendChild(node);
            }
            if (!trusted) SanitizeAltChunk(wrapper, options);
        }

        private bool AppendAltChunkWordDocument(IDocument htmlDoc, IElement wrapper, WordEmbeddedDocument chunk, WordHtmlExportOptions options,
            int chunkNumber, CancellationToken cancellationToken) {
            if (options.AltChunkDepth >= MaxAltChunkDepth) {
                AddExportDiagnostic(options, "word-alt-chunk-not-converted",
                    "An embedded Word document nested more than " + MaxAltChunkDepth.ToString(CultureInfo.InvariantCulture) + " levels deep was left out.",
                    OfficeConversionLossKind.Omission);
                return false;
            }

            using var stream = new MemoryStream(chunk.ToBytes(), writable: false);
            using WordDocument chunkDocument = WordDocument.Load(stream, cancellationToken: cancellationToken);
            WordHtmlExportOptions chunkOptions = options.Clone();
            chunkOptions.AltChunkDepth = options.AltChunkDepth + 1;
            chunkOptions.DocumentOutput.Shell = OfficeHtmlShell.Fragment;
            chunkOptions.DocumentOutput.DefaultStyles = OfficeHtmlStyleDelivery.None;
            chunkOptions.IncludeHeadersAndFooters = false;
            chunkOptions.IncludeSectionMetadata = false;
            chunkOptions.IncludeCustomProperties = false;
            chunkOptions.ImageFileNamePrefix = options.ImageFileNamePrefix + "-chunk" + chunkNumber.ToString(CultureInfo.InvariantCulture) + "-";
            string html = new WordToHtmlConverter().Convert(chunkDocument, chunkOptions, cancellationToken);
            options.ConversionReport.AddRange(chunkOptions.ConversionReport);
            AppendAltChunkHtml(htmlDoc, wrapper, html, options, trusted: true);
            return true;
        }

        /// <summary>
        /// Removes what would run code, load another page or restyle the whole page from imported HTML, and
        /// reports what was removed.
        /// </summary>
        private static void SanitizeAltChunk(IElement wrapper, WordHtmlExportOptions options) {
            bool removedActiveContent = false;
            bool removedStyles = false;
            foreach (IElement element in wrapper.QuerySelectorAll("*").ToArray()) {
                if (element.Parent == null) continue;
                string name = element.LocalName;
                if (AltChunkActiveElements.Contains(name)) {
                    element.Remove();
                    removedActiveContent = true;
                    continue;
                }
                if (AltChunkStyleElements.Contains(name)) {
                    element.Remove();
                    removedStyles = true;
                    continue;
                }
                if (AltChunkDocumentElements.Contains(name)) {
                    element.Remove();
                    continue;
                }

                foreach (IAttr attribute in element.Attributes.ToArray()) {
                    if (IsUnsafeAltChunkAttribute(attribute)) {
                        element.RemoveAttribute(attribute.NamespaceUri, attribute.LocalName);
                        removedActiveContent = true;
                    }
                }
            }

            if (removedActiveContent) {
                AddExportDiagnostic(options, "word-alt-chunk-active-content-removed",
                    "An embedded HTML document's scripts, frames, embedded objects, event handlers or unsafe links were left out.",
                    OfficeConversionLossKind.Omission);
            }
            if (removedStyles) {
                AddExportDiagnostic(options, "word-alt-chunk-styles-dropped",
                    "An embedded HTML document's style sheets were left out, so its content keeps only its inline styles.",
                    OfficeConversionLossKind.Approximation);
            }
        }

        private static bool IsUnsafeAltChunkAttribute(IAttr attribute) {
            string name = attribute.LocalName;
            if (name.StartsWith("on", StringComparison.OrdinalIgnoreCase)) return true;
            if (AltChunkDroppedAttributes.Contains(name)) return true;
            string value = attribute.Value ?? string.Empty;
            if (name.Equals("style", StringComparison.OrdinalIgnoreCase)) {
                return AltChunkUnsafeStyleTokens.Any(_ => value.IndexOf(_, StringComparison.OrdinalIgnoreCase) >= 0);
            }
            if (!AltChunkUrlAttributes.Contains(name)) return false;
            if (value.Trim().Length == 0) return false;
            HtmlUrlPolicy policy = name.Equals("href", StringComparison.OrdinalIgnoreCase) ? ExportLinkPolicy : ExportImageSourcePolicy;
            return !HtmlUrlPolicyEvaluator.IsAllowed(value, policy);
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
                    if (attribute.LocalName.Equals("href", StringComparison.OrdinalIgnoreCase)) {
                        if (value.StartsWith("#", StringComparison.Ordinal) && ids.Contains(value.Substring(1))) {
                            element.SetAttribute(attribute.NamespaceUri, attribute.Name, "#" + prefix + value.Substring(1));
                        }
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
