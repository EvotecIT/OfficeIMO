using System.Globalization;

namespace OfficeIMO.Html;

internal static partial class RtfHtmlReader {
    private sealed partial class ReadContext {
        private bool TryReadDocumentMetadata(IElement token) {
            switch (token.LocalName) {
                case "head":
                    _headDepth++;
                    return true;
                case "title":
                    if (_headDepth > 0) {
                        _titleDepth++;
                        _titleText ??= new StringBuilder();
                        return true;
                    }

                    break;
                case "meta":
                    if (_headDepth > 0) {
                        ReadMeta(token);
                        return true;
                    }

                    break;
            }

            return _headDepth > 0;
        }

        private bool EndDocumentMetadata(string name) {
            switch (name) {
                case "title":
                    if (_titleDepth > 0) {
                        _titleDepth--;
                        if (_titleDepth == 0 && _titleText != null && !string.IsNullOrWhiteSpace(_titleText.ToString()) && string.IsNullOrWhiteSpace(_document.Properties.Title)) {
                            _document.Properties.Title = _titleText.ToString().Trim();
                        }

                        return true;
                    }

                    break;
                case "head":
                    if (_headDepth > 0) {
                        _headDepth--;
                        return true;
                    }

                    break;
            }

            return _headDepth > 0;
        }

        private bool AppendDocumentMetadataText(string text) {
            if (_titleDepth > 0) {
                _titleText ??= new StringBuilder();
                _titleText.Append(text);
                return true;
            }

            return _headDepth > 0;
        }

        private void ReadMeta(IElement token) {
            string? name = GetAttribute(token, "name");
            string? content = GetAttribute(token, "content");
            if (string.IsNullOrWhiteSpace(name)) {
                return;
            }

            switch (name!.Trim().ToLowerInvariant()) {
                case "author":
                case "officeimo-rtf-author":
                    _document.Properties.Author = EmptyToNull(content);
                    break;
                case "keywords":
                case "officeimo-rtf-keywords":
                    _document.Properties.Keywords = EmptyToNull(content);
                    break;
                case "description":
                case "officeimo-rtf-subject":
                    _document.Properties.Subject = EmptyToNull(content);
                    break;
                case "officeimo-rtf-title":
                    _document.Properties.Title = EmptyToNull(content);
                    break;
                case "officeimo-rtf-manager":
                    _document.Properties.Manager = EmptyToNull(content);
                    break;
                case "officeimo-rtf-company":
                    _document.Properties.Company = EmptyToNull(content);
                    break;
                case "officeimo-rtf-operator":
                    _document.Properties.LastModifiedBy = EmptyToNull(content);
                    break;
                case "officeimo-rtf-category":
                    _document.Properties.Category = EmptyToNull(content);
                    break;
                case "officeimo-rtf-comments":
                    _document.Properties.Description = EmptyToNull(content);
                    break;
                case "officeimo-rtf-hyperlink-base":
                    _document.Properties.HyperlinkBase = EmptyToNull(content);
                    break;
                case "officeimo-rtf-created":
                    _document.Properties.Created = ParseTimestamp(content);
                    break;
                case "officeimo-rtf-revised":
                    _document.Properties.Modified = ParseTimestamp(content);
                    break;
                case "officeimo-rtf-printed":
                    _document.Properties.LastPrinted = ParseTimestamp(content);
                    break;
                case "officeimo-rtf-backed-up":
                    _document.Properties.BackedUp = ParseTimestamp(content);
                    break;
                case "officeimo-rtf-editing-minutes":
                    _document.Properties.EditingMinutes = ParseInteger(content);
                    break;
                case "officeimo-rtf-pages":
                    _document.Properties.NumberOfPages = ParseInteger(content);
                    break;
                case "officeimo-rtf-words":
                    _document.Properties.NumberOfWords = ParseInteger(content);
                    break;
                case "officeimo-rtf-characters":
                    _document.Properties.NumberOfCharacters = ParseInteger(content);
                    break;
                case "officeimo-rtf-characters-with-spaces":
                    _document.Properties.NumberOfCharactersWithSpaces = ParseInteger(content);
                    break;
                case "officeimo-rtf-internal-version":
                    _document.Properties.InternalVersion = ParseInteger(content);
                    break;
                case "officeimo-rtf-header-footer":
                    ReadHeaderFooter(token, content);
                    break;
                case "officeimo-rtf-colors":
                    ApplyColorTable(RtfHtmlMetadataCodec.Decode(content));
                    break;
                case "officeimo-rtf-document-layout":
                    ApplyDocumentLayout(RtfHtmlMetadataCodec.Decode(content));
                    break;
                case "officeimo-rtf-document-settings":
                    ApplyDocumentSettings(RtfHtmlMetadataCodec.Decode(content));
                    break;
                case "officeimo-rtf-fonts":
                    ApplyFontTable(RtfHtmlMetadataCodec.Decode(content));
                    break;
                case "officeimo-rtf-styles":
                    ApplyStylesheet(RtfHtmlMetadataCodec.Decode(content));
                    break;
                case "officeimo-rtf-lists":
                    ApplyListTables(RtfHtmlMetadataCodec.Decode(content));
                    break;
                case "officeimo-rtf-user-properties":
                    ApplyUserProperties(RtfHtmlMetadataCodec.Decode(content));
                    break;
                case "officeimo-rtf-document-variables":
                    ApplyDocumentVariables(RtfHtmlMetadataCodec.Decode(content));
                    break;
                case "officeimo-rtf-revision-tables":
                    ApplyRevisionTables(RtfHtmlMetadataCodec.Decode(content));
                    break;
                case "officeimo-rtf-file-references":
                    ApplyFileReferences(RtfHtmlMetadataCodec.Decode(content));
                    break;
                case "officeimo-rtf-xml-namespaces":
                    ApplyXmlNamespaces(RtfHtmlMetadataCodec.Decode(content));
                    break;
            }
        }

        private void ReadHeaderFooter(IElement token, string? encodedContent) {
            if (!TryParseHeaderFooterKind(GetAttribute(token, "data-officeimo-rtf-kind"), out RtfHeaderFooterKind kind)) {
                return;
            }

            string? html = encodedContent == string.Empty ? string.Empty : DecodeString(encodedContent);
            if (html == null) {
                return;
            }

            var headerFooter = new RtfHeaderFooter(kind);
            _document.AddParsedHeaderFooter(headerFooter);
            if (int.TryParse(GetAttribute(token, "data-officeimo-rtf-section-index"),
                System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out int sectionIndex)) {
                _pendingSectionHeaders.Add(new KeyValuePair<RtfHeaderFooter, int>(headerFooter, sectionIndex));
            }
            if (html.Length == 0) return;
            RtfDocument contentDocument = HtmlConversionDocument.Parse(html!).ConvertToRtfWithEvidence().RequireValue();
            foreach (RtfParagraph paragraph in contentDocument.Paragraphs) {
                RtfParagraph target = headerFooter.AddParagraph();
                CopyParagraphInlines(paragraph, target, contentDocument);
            }
        }

        private readonly List<KeyValuePair<RtfHeaderFooter, int>> _pendingSectionHeaders = new List<KeyValuePair<RtfHeaderFooter, int>>();

        internal void CompleteHeaderFooterOwnership() {
            foreach (KeyValuePair<RtfHeaderFooter, int> pending in _pendingSectionHeaders) {
                if (pending.Value >= 0 && pending.Value < _document.Sections.Count) {
                    _document.Sections[pending.Value].AddParsedHeaderFooter(pending.Key);
                }
            }
        }

        private static bool TryParseHeaderFooterKind(string? value, out RtfHeaderFooterKind kind) {
            switch ((value ?? string.Empty).Trim().ToLowerInvariant()) {
                case "header":
                    kind = RtfHeaderFooterKind.Header;
                    return true;
                case "left-header":
                case "headerl":
                    kind = RtfHeaderFooterKind.LeftHeader;
                    return true;
                case "right-header":
                case "headerr":
                    kind = RtfHeaderFooterKind.RightHeader;
                    return true;
                case "first-header":
                case "headerf":
                    kind = RtfHeaderFooterKind.FirstHeader;
                    return true;
                case "footer":
                    kind = RtfHeaderFooterKind.Footer;
                    return true;
                case "left-footer":
                case "footerl":
                    kind = RtfHeaderFooterKind.LeftFooter;
                    return true;
                case "right-footer":
                case "footerr":
                    kind = RtfHeaderFooterKind.RightFooter;
                    return true;
                case "first-footer":
                case "footerf":
                    kind = RtfHeaderFooterKind.FirstFooter;
                    return true;
                default:
                    kind = RtfHeaderFooterKind.Header;
                    return false;
            }
        }

        private static string? EmptyToNull(string? value) {
            return string.IsNullOrWhiteSpace(value) ? null : value;
        }

        private static int? ParseInteger(string? value) {
            return int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int parsed) && parsed >= 0
                ? parsed
                : null;
        }

        private static DateTimeOffset? ParseTimestamp(string? value) {
            return DateTimeOffset.TryParse(value, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal, out DateTimeOffset parsed)
                ? parsed
                : null;
        }
    }
}
