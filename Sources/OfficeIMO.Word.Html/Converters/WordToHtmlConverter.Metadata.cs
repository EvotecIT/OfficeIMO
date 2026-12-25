using AngleSharp.Dom;
using OfficeIMO.Html;
using System.Globalization;

namespace OfficeIMO.Word.Html {
    internal partial class WordToHtmlConverter {
        private static void AppendHeadMetadata(
            WordDocument document,
            IDocument htmlDoc,
            IElement head,
            WordHtmlExportOptions options,
            CancellationToken cancellationToken) {
            if (options.DocumentOutput.Shell == OfficeHtmlShell.Fragment) {
                AppendDefaultStyles(document, htmlDoc, head, options);
                return;
            }

            ApplyDocumentShellMetadata(document, htmlDoc, options);

            var charset = CreateOutputElement(htmlDoc, "meta");
            SetOutputAttribute(htmlDoc, charset, "charset", "UTF-8", "DocumentMetadata:charset");
            head.AppendChild(charset);

            if (options.DocumentOutput.DefaultStyles != OfficeHtmlStyleDelivery.None && !options.AdditionalMetaTags.Any(tag =>
                string.Equals(tag.Name, "viewport", StringComparison.OrdinalIgnoreCase))) {
                var viewport = CreateOutputElement(htmlDoc, "meta");
                SetOutputAttribute(htmlDoc, viewport, "name", "viewport", "DocumentMetadata:viewport-name");
                SetOutputAttribute(htmlDoc, viewport, "content", "width=device-width, initial-scale=1", "DocumentMetadata:viewport-content");
                head.AppendChild(viewport);
            }

            var props = document.Properties;
            var title = CreateOutputElement(htmlDoc, "title");
            var titleText = !string.IsNullOrWhiteSpace(options.DocumentOutput.Title)
                ? options.DocumentOutput.Title!
                : !string.IsNullOrEmpty(props?.Title) ? props!.Title!
                : GetFirstHeadingText(htmlDoc, document, options) ?? options.DocumentOutput.TitleFallback ?? "Document";
            SetMetadataText(htmlDoc, title, titleText, "DocumentMetadata:title");
            head.AppendChild(title);

            if (props != null) {
                AddMeta(htmlDoc, head, "author", props.Author);
                AddMeta(htmlDoc, head, "description", props.Description);
                AddMeta(htmlDoc, head, "keywords", props.Keywords);
                AddMeta(htmlDoc, head, "subject", props.Subject);
            }

            if (options.IncludeCustomProperties) {
                foreach (var property in document.CustomProperties) {
                    cancellationToken.ThrowIfCancellationRequested();
                    AddCustomPropertyMeta(htmlDoc, head, property.Key, property.Value);
                }
            }

            foreach (var (name, content) in options.AdditionalMetaTags) {
                cancellationToken.ThrowIfCancellationRequested();
                if (!string.IsNullOrEmpty(name)) {
                    var meta = CreateOutputElement(htmlDoc, "meta");
                    SetOutputAttribute(htmlDoc, meta, "name", name, "AdditionalMeta:name");
                    if (!string.IsNullOrEmpty(content)) {
                        SetOutputAttribute(htmlDoc, meta, "content", content, "AdditionalMeta:content");
                    }
                    head.AppendChild(meta);
                }
            }

            foreach (var (rel, href) in options.AdditionalLinkTags) {
                cancellationToken.ThrowIfCancellationRequested();
                if (!string.IsNullOrEmpty(rel) && IsExportableLink(href, options, "AdditionalLink")) {
                    var link = CreateOutputElement(htmlDoc, "link");
                    SetOutputAttribute(htmlDoc, link, "rel", rel, "AdditionalLink:rel");
                    SetOutputAttribute(htmlDoc, link, "href", href, "AdditionalLink:href");
                    head.AppendChild(link);
                }
            }

            AppendDefaultStyles(document, htmlDoc, head, options);
        }

        private static void AppendDefaultStyles(WordDocument document, IDocument htmlDoc, IElement head, WordHtmlExportOptions options) {
            OfficeHtmlDocumentOptions output = options.DocumentOutput;
            if (output.DefaultStyles == OfficeHtmlStyleDelivery.None) return;
            if (output.DefaultStyles == OfficeHtmlStyleDelivery.Inline) {
                var style = CreateOutputElement(htmlDoc, "style");
                SetMetadataText(htmlDoc, style, GetDefaultCss(document, options), "DocumentMetadata:default-css");
                head.AppendChild(style);
                return;
            }
            string href = output.DefaultStyles == OfficeHtmlStyleDelivery.Link
                ? output.StylesheetHref!
                : OfficeHtmlDocumentShell.WriteStylesheetFile(output, GetDefaultCss(document, options));
            var link = CreateOutputElement(htmlDoc, "link");
            SetOutputAttribute(htmlDoc, link, "rel", "stylesheet", "DocumentMetadata:stylesheet-rel");
            SetOutputAttribute(htmlDoc, link, "href", href, "DocumentMetadata:stylesheet-href");
            head.AppendChild(link);
        }

        private static string GetDefaultCss(WordDocument document, WordHtmlExportOptions options) =>
            (options.Theme != null ? OfficeHtmlDocumentShell.GetThemeCss(options.Theme)
                : options.Style == OfficeIMO.OfficeHtmlStyle.WordLike && options.ExportProfile == WordHtmlExportProfile.SemanticDocument
                    ? WordHtmlResources.DocumentCss
                    : OfficeHtmlDocumentShell.GetThemeCss(options.Style))
            + GetDocumentSpacingCss(document, options) + "li>p{margin:0}" + GetDocumentFontCss(document, options) + GetDocumentTextCss(document, options) + GetDocumentTypographyCss(document, options)
            // The print rules size the page boxes of a whole document; a fragment leaves printing to its host page.
            + (options.IncludeSectionMetadata && options.DocumentOutput.Shell == OfficeHtmlShell.Document ? GetPageRulesCss(document) : string.Empty);

        private static void ApplyDocumentShellMetadata(WordDocument document, IDocument htmlDoc, WordHtmlExportOptions options) {
            var language = options.DocumentOutput.Language ?? document.Settings.Language;
            if (!string.IsNullOrWhiteSpace(language)) {
                SetOutputAttribute(
                    htmlDoc,
                    htmlDoc.DocumentElement,
                    "lang",
                    language!.Trim(),
                    "DocumentMetadata:language");
            }

            SetOutputAttribute(
                htmlDoc,
                htmlDoc.DocumentElement,
                "data-officeimo-profile",
                GetProfileName(options),
                "DocumentMetadata:profile");
            if (htmlDoc.Body != null) {
                SetOutputAttribute(
                    htmlDoc,
                    htmlDoc.Body,
                    "class",
                    OfficeHtmlDocumentShell.MergeBodyClasses("officeimo-html officeimo-word-html", options.DocumentOutput.BodyClass),
                    "DocumentMetadata:body-class");
            }
        }

        /// <summary>The profile name written to the root element; HTML importers recognize it.</summary>
        private static string GetProfileName(WordHtmlExportOptions options) => (options.ExportProfile switch {
            WordHtmlExportProfile.DocumentRoundTrip => OfficeHtmlConversionProfile.WordDocumentRoundTrip,
            WordHtmlExportProfile.PrintReview => OfficeHtmlConversionProfile.WordPrintReview,
            _ => OfficeHtmlConversionProfile.WordSemanticDocument
        }).ToString();

        private static void AddMeta(IDocument htmlDoc, IElement head, string name, string? value) {
            if (!string.IsNullOrEmpty(value)) {
                var meta = CreateOutputElement(htmlDoc, "meta");
                SetOutputAttribute(htmlDoc, meta, "name", name, "DocumentMetadata:" + name + ":name");
                SetOutputAttribute(htmlDoc, meta, "content", value!, "DocumentMetadata:" + name);
                head.AppendChild(meta);
            }
        }

        private static void AddCustomPropertyMeta(IDocument htmlDoc, IElement head, string name, OfficeCustomProperty property) {
            if (string.IsNullOrWhiteSpace(name)) {
                return;
            }

            var value = FormatCustomPropertyValue(property);
            if (value == null) {
                return;
            }

            var meta = CreateOutputElement(htmlDoc, "meta");
            SetOutputAttribute(htmlDoc, meta, "name", "word:custom:" + name, "CustomDocumentMetadata:name");
            SetOutputAttribute(htmlDoc, meta, "content", value, "CustomDocumentMetadata:content");
            SetOutputAttribute(htmlDoc, meta, "data-word-custom-property", name, "CustomDocumentMetadata:property-name");
            SetOutputAttribute(htmlDoc, meta, "data-property-type", property.PropertyType.ToString(), "CustomDocumentMetadata:property-type");
            head.AppendChild(meta);
        }

        private static void SetMetadataText(
            IDocument htmlDoc,
            IElement element,
            string value,
            string source) {
            ReserveOutputCharacters(
                htmlDoc,
                // Style content is raw text. In particular, a child selector is written as >, not &gt;.
                element.LocalName == "style" ? value.Length : GetHtmlEncodedLength(value, attributeValue: false),
                "Generated HTML metadata exceeds the configured output-character limit before DOM construction.",
                source);
            element.TextContent = value;
        }

        private static string? FormatCustomPropertyValue(OfficeCustomProperty property) {
            if (property.Value == null) {
                return null;
            }

            return property.PropertyType switch {
                OfficeCustomPropertyType.YesNo => property.Value is bool value ? value.ToString().ToLowerInvariant() : property.Value.ToString(),
                OfficeCustomPropertyType.DateTime => property.Value is DateTime value ? value.ToString("O", CultureInfo.InvariantCulture) : property.Value.ToString(),
                OfficeCustomPropertyType.NumberInteger => System.Convert.ToString(property.Value, CultureInfo.InvariantCulture),
                OfficeCustomPropertyType.NumberDouble => OfficeIMO.OfficeRoundTripNumberText.FormatObject(property.Value, CultureInfo.InvariantCulture),
                _ => property.Value.ToString()
            };
        }
    }
}
