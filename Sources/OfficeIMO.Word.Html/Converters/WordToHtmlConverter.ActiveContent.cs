using AngleSharp.Dom;
using OfficeIMO.Html;

namespace OfficeIMO.Word.Html {
    internal partial class WordToHtmlConverter {
        // Markup the document supplies (an embedded HTML document, an SVG picture written inline) keeps its
        // content, not what would run code or load other pages when a reader opens the HTML.
        private static readonly HashSet<string> ActiveContentElements = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
            "script", "noscript", "template", "iframe", "frame", "frameset", "object", "embed", "applet", "portal",
            "input", "button", "select", "textarea", "option", "optgroup", "datalist",
            "animate", "animatemotion", "animatetransform", "set", "handler", "listener"
        };

        private static readonly HashSet<string> ActiveContentStyleElements = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
            "style", "link"
        };

        private static readonly HashSet<string> ActiveContentDocumentElements = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
            "head", "title", "meta", "base"
        };

        private static readonly HashSet<string> ActiveContentUrlAttributes = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
            "href", "src", "action", "formaction", "background", "poster", "cite", "data", "codebase", "dynsrc", "lowsrc", "ping"
        };

        private static readonly HashSet<string> ActiveContentDroppedAttributes = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
            "srcset", "imagesrcset", "srcdoc", "contenteditable", "autofocus", "form", "formaction", "action"
        };

        private static readonly string[] UnsafeStyleTokens = {
            "expression(", "javascript:", "vbscript:", "-moz-binding", "behavior:"
        };

        /// <summary>
        /// Removes from document-supplied markup what would run code, load another page or load a resource a reader's
        /// browser should not, and reports whether anything was removed. Style sheets are removed too unless
        /// <paramref name="keepStyleSheets"/> is set, as an SVG picture's own style sheet is part of the picture.
        /// </summary>
        private static (bool RemovedActiveContent, bool RemovedStyleSheets) RemoveActiveContent(IElement root, bool includeRoot, bool keepStyleSheets) {
            bool removedActiveContent = false;
            bool removedStyleSheets = false;
            IEnumerable<IElement> elements = root.QuerySelectorAll("*");
            if (includeRoot) elements = new[] { root }.Concat(elements);
            foreach (IElement element in elements.ToArray()) {
                if (element != root && element.Parent == null) continue;
                string name = element.LocalName;
                if (name.Equals("form", StringComparison.OrdinalIgnoreCase) && element.Parent is { } parent) {
                    foreach (var child in element.ChildNodes.ToArray()) parent.InsertBefore(child, element);
                    element.Remove();
                    removedActiveContent = true;
                    continue;
                }
                if (ActiveContentElements.Contains(name)) {
                    element.Remove();
                    removedActiveContent = true;
                    continue;
                }
                if (!keepStyleSheets && ActiveContentStyleElements.Contains(name)) {
                    element.Remove();
                    removedStyleSheets = true;
                    continue;
                }
                if (!keepStyleSheets && ActiveContentDocumentElements.Contains(name)) {
                    element.Remove();
                    continue;
                }

                foreach (IAttr attribute in element.Attributes.ToArray()) {
                    if (IsUnsafeAttribute(element, attribute)) {
                        element.RemoveAttribute(attribute.NamespaceUri, attribute.LocalName);
                        removedActiveContent = true;
                    }
                }
            }
            return (removedActiveContent, removedStyleSheets);
        }

        private static bool IsUnsafeAttribute(IElement element, IAttr attribute) {
            string name = attribute.LocalName;
            if (name.StartsWith("on", StringComparison.OrdinalIgnoreCase)) return true;
            if (ActiveContentDroppedAttributes.Contains(name)) return true;
            string value = attribute.Value ?? string.Empty;
            if (name.Equals("style", StringComparison.OrdinalIgnoreCase)
                && UnsafeStyleTokens.Any(_ => value.IndexOf(_, StringComparison.OrdinalIgnoreCase) >= 0)) {
                return true;
            }
            if (ActiveContentUrlAttributes.Contains(name)) {
                if (value.Trim().Length == 0) return false;
                // A link goes where the reader clicks; any other URL, an SVG image's href included, loads a resource.
                bool link = name.Equals("href", StringComparison.OrdinalIgnoreCase)
                    && (element.LocalName.Equals("a", StringComparison.OrdinalIgnoreCase) || element.LocalName.Equals("area", StringComparison.OrdinalIgnoreCase));
                return !HtmlUrlPolicyEvaluator.IsAllowed(value, link ? ExportLinkPolicy : ExportImageSourcePolicy);
            }
            // Inline styles and SVG presentation attributes (fill, clip-path, mask, filter) load url() resources.
            if (value.IndexOf('(') >= 0) {
                return HtmlResourcePipeline.ExtractCssUrls(value).Any(_ => !HtmlUrlPolicyEvaluator.IsAllowed(_, ExportImageSourcePolicy));
            }
            return false;
        }
    }
}
