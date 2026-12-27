using OfficeIMO.Html.Dom;
using System.Text.RegularExpressions;

namespace OfficeIMO.Chm {

    public sealed partial class ChmDocument {
        private static readonly string[] ImageUrlAttributes = { "src", "data-src", "data-original", "data-original-src", "data-lazy-src" };
        private static readonly string[] ImageSetAttributes = { "srcset", "data-srcset", "data-original-srcset", "data-lazy-srcset" };
        private static readonly Regex LocalCssUrl = new Regex(@"\burl\(\s*(?:(?<quote>['""])(?<reference>#[^ \t\r\n\f)'""]+)\k<quote>|(?<reference>#(?:[^ \t\r\n\f()'""\\]|\\[^\r\n\f])+))\s*\)",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromMilliseconds(100));

        private void EmbedImages(HtmlElement element, ChmConversionOptions options, string sourcePath, ref long bytes,
            List<OfficeDiagnostic> diagnostics, CancellationToken token) {
            foreach (string name in ImageUrlAttributes) {
                token.ThrowIfCancellationRequested();
                string? source = element.GetAttribute(name);
                if (source == null) continue;
                string? embedded = EmbedImageReference(source, options, sourcePath, ref bytes, diagnostics);
                if (embedded == null) element.RemoveAttribute(name);
                else element.SetAttribute(name, embedded);
            }
            foreach (string name in ImageSetAttributes) {
                string? source = element.GetAttribute(name);
                if (source == null) continue;
                var candidates = new List<string>();
                foreach (HtmlSrcSetCandidate candidate in HtmlSrcSetParser.Enumerate(source)) {
                    token.ThrowIfCancellationRequested();
                    string? embedded = EmbedImageReference(candidate.Url, options, sourcePath, ref bytes, diagnostics);
                    if (embedded != null) candidates.Add(embedded + (candidate.Descriptor.Length == 0 ? string.Empty : " " + candidate.Descriptor));
                }
                if (candidates.Count == 0) element.RemoveAttribute(name);
                else element.SetAttribute(name, string.Join(", ", candidates));
            }
        }

        private string? EmbedImageReference(string source, ChmConversionOptions options, string sourcePath, ref long bytes,
            List<OfficeDiagnostic> diagnostics) {
            ChmEntry? entry;
            string fragment = string.Empty;
            if (Uri.TryCreate(source, UriKind.Absolute, out Uri? uri)) {
                if (uri.Scheme != "chm" || uri.Host != "archive") return source;
                entry = FindUriEntry(uri);
                fragment = uri.Fragment;
            } else {
                entry = FindEntry(source, sourcePath);
                int hash = source.IndexOf('#');
                if (hash >= 0) fragment = source.Substring(hash);
            }
            if (entry == null || entry.IsSystem || entry.IsDirectory) {
                diagnostics.Add(new global::OfficeIMO.OfficeDiagnostic("CHM_IMAGE_MISSING", global::OfficeIMO.OfficeDiagnosticSeverity.Warning, "An image reference has no embedded resource.", sourcePath, "OfficeIMO.Chm", OfficeConversionLossKind.Omission));
                return null;
            }
            if (entry.Length > options.MaxEmbeddedImageBytes || entry.Length > options.MaxTotalEmbeddedImageBytes - bytes)
                throw entry.Length > options.MaxEmbeddedImageBytes
                    ? ChmBinary.Limit("CONVERSION_LIMIT", nameof(ChmConversionOptions.MaxEmbeddedImageBytes), options.MaxEmbeddedImageBytes, "An embedded image exceeds MaxEmbeddedImageBytes.")
                    : ChmBinary.Limit("CONVERSION_LIMIT", nameof(ChmConversionOptions.MaxTotalEmbeddedImageBytes), options.MaxTotalEmbeddedImageBytes, "Embedded images exceed MaxTotalEmbeddedImageBytes.");
            bytes += entry.Length;
            return "data:" + GetMediaType(entry.Path) + ";base64," + Convert.ToBase64String(entry.ToBytes()) + fragment;
        }

        private void RewriteSvgReferences(HtmlElement element, string prefix, string sourcePath, Dictionary<string, string> anchors,
            ChmConversionOptions options, ref long embeddedBytes, List<OfficeDiagnostic> diagnostics, CancellationToken token) {
            if (element.NamespaceUri != "http://www.w3.org/2000/svg") return;
            foreach (HtmlAttribute attribute in element.Attributes.ToArray()) {
                token.ThrowIfCancellationRequested();
                string? value = attribute.Value;
                if (attribute.LocalName == "href" && (attribute.NamespaceUri.Length == 0 || attribute.NamespaceUri == "http://www.w3.org/1999/xlink")) {
                    if (element.LocalName == "a" || IsSameTopicFragment(value, sourcePath)) {
                        value = RewriteBookLink(value, sourcePath, anchors);
                        if (value == null)
                            diagnostics.Add(new global::OfficeIMO.OfficeDiagnostic("CHM_LINK_OMITTED", global::OfficeIMO.OfficeDiagnosticSeverity.Warning, "An SVG link targets a missing or unselected help topic.", sourcePath, "OfficeIMO.Chm", OfficeConversionLossKind.Omission));
                    } else if (options.EmbedImages && (element.LocalName == "image" || element.LocalName == "feImage"))
                        value = EmbedImageReference(value, options, sourcePath, ref embeddedBytes, diagnostics);
                    // Other SVG hrefs address resources, such as external <use>
                    // definitions. Preserve their URI for the archive resolver.
                } else value = LocalCssUrl.Replace(value, match => {
                    Group reference = match.Groups["reference"];
                    int position = reference.Index - match.Index + 1;
                    return match.Value.Insert(position, prefix + "-");
                });
                if (value == null) element.RemoveAttribute(attribute.NamespaceUri, attribute.LocalName);
                else if (value != attribute.Value) element.SetAttribute(attribute.Name, value, attribute.NamespaceUri);
            }
        }

        private bool IsSameTopicFragment(string reference, string sourcePath) => reference.StartsWith("#", StringComparison.Ordinal) ||
            (Uri.TryCreate(reference, UriKind.Absolute, out Uri? uri) && uri.Scheme == "chm" && uri.Host == "archive" && uri.Fragment.Length > 0 &&
                string.Equals(FindUriEntry(uri)?.Path, sourcePath, StringComparison.OrdinalIgnoreCase));
    }
}
