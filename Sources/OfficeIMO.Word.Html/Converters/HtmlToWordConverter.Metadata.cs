using AngleSharp.Dom;
using System.Globalization;

namespace OfficeIMO.Word.Html {
    internal partial class HtmlToWordConverter {
        private static void ApplyDocumentMetadata(WordDocument document, IDocument htmlDocument) {
            var language = GetDocumentLanguage(htmlDocument);
            if (!string.IsNullOrWhiteSpace(language)) {
                document.Settings.Language = language;
            }

            ApplyBuiltinDocumentProperties(document, htmlDocument);
            ApplyCustomDocumentProperties(document, htmlDocument);
        }

        private static string? GetDocumentLanguage(IDocument htmlDocument) {
            var root = htmlDocument.DocumentElement;
            var language = root?.GetAttribute("lang");
            if (string.IsNullOrWhiteSpace(language)) {
                language = root?.GetAttribute("xml:lang");
            }
            if (string.IsNullOrWhiteSpace(language)) {
                language = htmlDocument.Body?.GetAttribute("lang");
            }
            if (string.IsNullOrWhiteSpace(language)) {
                language = htmlDocument.Body?.GetAttribute("xml:lang");
            }

            return string.IsNullOrWhiteSpace(language) ? null : language!.Trim();
        }

        private static void ApplyBuiltinDocumentProperties(WordDocument document, IDocument htmlDocument) {
            var props = document.Properties;
            var title = htmlDocument.QuerySelector("title")?.TextContent;
            var normalizedTitle = string.IsNullOrWhiteSpace(title) ? null : title!.Trim();
            if (!string.IsNullOrWhiteSpace(normalizedTitle) && !string.Equals(normalizedTitle, "Document", StringComparison.OrdinalIgnoreCase)) {
                props.Title = normalizedTitle;
            }

            foreach (var meta in htmlDocument.QuerySelectorAll("meta[name]")) {
                var name = meta.GetAttribute("name");
                var content = meta.GetAttribute("content");
                if (string.IsNullOrWhiteSpace(name) || string.IsNullOrWhiteSpace(content)) {
                    continue;
                }

                switch (name!.Trim().ToLowerInvariant()) {
                    case "author":
                    case "creator":
                        props.Author = content!.Trim();
                        break;
                    case "description":
                        props.Description = content!.Trim();
                        break;
                    case "keywords":
                        props.Keywords = content!.Trim();
                        break;
                    case "subject":
                        props.Subject = content!.Trim();
                        break;
                }
            }
        }

        private static void ApplyCustomDocumentProperties(WordDocument document, IDocument htmlDocument) {
            foreach (var meta in htmlDocument.QuerySelectorAll("meta[data-word-custom-property]")) {
                var name = meta.GetAttribute("data-word-custom-property");
                if (string.IsNullOrWhiteSpace(name)) {
                    continue;
                }

                document.CustomProperties.Set(name!.Trim(), CreateCustomDocumentProperty(
                    meta.GetAttribute("content") ?? string.Empty,
                    meta.GetAttribute("data-property-type")));
            }
        }

        private static OfficeCustomProperty CreateCustomDocumentProperty(string content, string? typeName) {
            if (!Enum.TryParse<OfficeCustomPropertyType>(typeName, true, out var propertyType)) {
                propertyType = OfficeCustomPropertyType.Text;
            }

            return propertyType switch {
                OfficeCustomPropertyType.YesNo when bool.TryParse(content, out var value) => new OfficeCustomProperty(value),
                OfficeCustomPropertyType.DateTime when DateTime.TryParse(content, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out var value) => new OfficeCustomProperty(value),
                OfficeCustomPropertyType.NumberInteger when int.TryParse(content, NumberStyles.Integer, CultureInfo.InvariantCulture, out var value) => new OfficeCustomProperty(value),
                OfficeCustomPropertyType.NumberDouble when OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(content, NumberStyles.Float, CultureInfo.InvariantCulture, out double value) => new OfficeCustomProperty(value),
                _ => new OfficeCustomProperty(content)
            };
        }

        private static string? GetElementLanguage(IElement element) {
            for (IElement? current = element; current != null; current = current.ParentElement) {
                var language = current.GetAttribute("lang");
                if (string.IsNullOrWhiteSpace(language)) {
                    language = current.GetAttribute("xml:lang");
                }
                if (!string.IsNullOrWhiteSpace(language)) {
                    return language!.Trim();
                }
            }

            return null;
        }
    }
}
