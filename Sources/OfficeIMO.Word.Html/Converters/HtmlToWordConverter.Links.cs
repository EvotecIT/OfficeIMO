using AngleSharp;
using AngleSharp.Css;
using AngleSharp.Css.Dom;
using AngleSharp.Css.Parser;
using AngleSharp.Dom;
using AngleSharp.Html.Dom;
using AngleSharp.Io;
using OfficeIMO.Html;
using OfficeIMO.OpenXml.Internal;
using System.Collections.Concurrent;
using System.Net;
using System.Net.Http;
using System.Security.Cryptography;
using System.Text.RegularExpressions;

namespace OfficeIMO.Word.Html {
    internal partial class HtmlToWordConverter {
        private enum CssDirectionResolution {
            LeftToRight,
            RightToLeft,
            Inherit,
            Revert
        }

        /// <summary>
        /// Records the bookmarks an export renamed because their Word name was taken, so links to the new id
        /// reach the bookmark under its Word name.
        /// </summary>
        private void CaptureRenamedBookmarks(IDocument document) {
            foreach (IElement element in document.QuerySelectorAll("[id][" + HtmlWordRoundTripMarkers.BookmarkNameAttribute + "]")) {
                string name = element.GetAttribute(HtmlWordRoundTripMarkers.BookmarkNameAttribute)!;
                if (name.Length > 0) _renamedBookmarks[element.GetAttribute("id")!] = name;
            }
        }

        private string ResolveBookmarkAnchor(string anchor) =>
            _renamedBookmarks.TryGetValue(anchor, out string? name) ? name : anchor;

        private static void AddBookmarkIfPresent(IElement element, WordParagraph paragraph) {
            // A bookmark the export renamed keeps its Word name beside the new id.
            var id = element.GetAttribute(HtmlWordRoundTripMarkers.BookmarkNameAttribute);
            if (string.IsNullOrEmpty(id)) {
                id = element.GetAttribute("id");
            }
            if (string.IsNullOrEmpty(id)) {
                id = element.GetAttribute("name");
            }
            if (string.IsNullOrEmpty(id)) {
                id = element.GetAttribute("data-bookmark");
            }
            if (!string.IsNullOrEmpty(id)) {
                WordBookmark.AddBookmark(paragraph, id!);
            }
        }

        private WordParagraph AddNoteReference(WordParagraph paragraph, string text, HtmlWordExportOptions options, WordHtmlNoteReferenceType? noteType = null) {
            var resolvedNoteType = noteType ?? options.NoteReferenceType;
            return resolvedNoteType == WordHtmlNoteReferenceType.Endnote
                ? paragraph.AddEndNote(text).Paragraph
                : paragraph.AddFootNote(text).Paragraph;
        }

        private WordParagraph AddNoteReference(WordParagraph paragraph, IReadOnlyList<string> paragraphs, HtmlWordExportOptions options, WordHtmlNoteReferenceType? noteType = null) {
            var noteReference = AddNoteReference(paragraph, paragraphs.Count == 0 ? string.Empty : paragraphs[0], options, noteType);
            if (paragraphs.Count <= 1) {
                return noteReference;
            }

            var resolvedNoteType = noteType ?? options.NoteReferenceType;
            var noteParagraphs = resolvedNoteType == WordHtmlNoteReferenceType.Endnote
                ? noteReference.EndNote?.Paragraphs
                : noteReference.FootNote?.Paragraphs;
            var current = noteParagraphs?.LastOrDefault();
            if (current == null) {
                return noteReference;
            }

            for (int i = 1; i < paragraphs.Count; i++) {
                current = current.AddParagraph(paragraphs[i] ?? string.Empty);
            }

            return noteReference;
        }

        private void TryLinkNoteReference(WordParagraph noteReference, string text, HtmlWordExportOptions options, WordHtmlNoteReferenceType? noteType = null) {
            if (!options.LinkNoteUrls) {
                return;
            }
            if (!TryCreateUriFromText(text, out var uri, out var displayText)) {
                return;
            }

            if (IsInvalidResolvedHref(uri, options)) {
                return;
            }

            var resolvedNoteType = noteType ?? options.NoteReferenceType;
            var noteParagraph = resolvedNoteType == WordHtmlNoteReferenceType.Endnote
                ? noteReference.EndNote?.Paragraphs?.FirstOrDefault()
                : noteReference.FootNote?.Paragraphs?.FirstOrDefault();
            if (noteParagraph == null) {
                return;
            }

            ReplaceNoteParagraphWithHyperlink(noteParagraph, uri, displayText);
        }

        private static void ReplaceNoteParagraphWithHyperlink(WordParagraph paragraph, Uri uri, string displayText) {
            if (paragraph == null) {
                return;
            }
            var runs = paragraph.Node().WElements("r").ToList();
            foreach (var run in runs) {
                if (run.WChild("footnoteRef").Exists) {
                    continue;
                }
                if (run.WChild("endnoteRef").Exists) {
                    continue;
                }
                run.Remove();
            }

            WordHyperlink.AddHyperlink(paragraph, displayText, uri);
        }

        private void InsertTopBookmarkIfNeeded(WordDocument doc) {
            if (!_pendingTopBookmark) {
                return;
            }

            if (doc.Bookmarks.Any(b => string.Equals(b.Name, "_top", StringComparison.OrdinalIgnoreCase))) {
                _pendingTopBookmark = false;
                return;
            }

            OfficeXmlNode firstParagraphElement = doc.BodyNode().ModelDescendants("p").FirstOrDefault();
            if (firstParagraphElement.IsNone) {
                return;
            }

            var firstParagraph = doc.ParagraphView(firstParagraphElement);
            WordBookmark.AddBookmark(firstParagraph, "_top");
            _pendingTopBookmark = false;
        }

        private static bool IsInvalidHref(string href, HtmlWordExportOptions options) {
            if (string.IsNullOrWhiteSpace(href)) {
                return true;
            }
            var trimmed = href.Trim();
            return !HtmlUrlPolicyEvaluator.IsAllowed(trimmed, options.HyperlinkUrlPolicy, allowEmptyFragment: false);
        }

        private static bool IsInvalidResolvedHref(Uri href, HtmlWordExportOptions options) {
            if (href == null) {
                return true;
            }

            string candidate = href.IsAbsoluteUri ? href.AbsoluteUri : href.ToString();
            return !HtmlUrlPolicyEvaluator.IsAllowed(candidate, options.HyperlinkUrlPolicy, allowEmptyFragment: false);
        }

        private static bool TryResolveHyperlinkUri(IElement element, string normalizedHref, out Uri resolvedUri) {
            resolvedUri = null!;
            if (normalizedHref.StartsWith("//", StringComparison.Ordinal)) {
                string scheme = TryGetHttpBaseScheme(element, out var baseScheme)
                    ? baseScheme
                    : Uri.UriSchemeHttps;
                if (Uri.TryCreate(scheme + ":" + normalizedHref, UriKind.Absolute, out var protocolRelativeUri)) {
                    resolvedUri = protocolRelativeUri;
                    return true;
                }

                return false;
            }

            if (Uri.TryCreate(normalizedHref, UriKind.Absolute, out var absUri)) {
                resolvedUri = absUri;
                return true;
            }

            if (element.BaseUrl != null && Uri.TryCreate(element.BaseUrl.Href, UriKind.Absolute, out var baseUri)) {
                if (Uri.TryCreate(baseUri, normalizedHref, out var relUri)) {
                    resolvedUri = relUri;
                    return true;
                }
            }

            if (Uri.TryCreate(normalizedHref, UriKind.RelativeOrAbsolute, out var fallbackUri)) {
                resolvedUri = fallbackUri;
                return true;
            }

            return false;
        }

        private static bool TryGetHttpBaseScheme(IElement element, out string scheme) {
            scheme = string.Empty;
            if (element.BaseUrl == null || !Uri.TryCreate(element.BaseUrl.Href, UriKind.Absolute, out var baseUri)) {
                return false;
            }

            if (!string.Equals(baseUri.Scheme, Uri.UriSchemeHttp, StringComparison.OrdinalIgnoreCase)
                && !string.Equals(baseUri.Scheme, Uri.UriSchemeHttps, StringComparison.OrdinalIgnoreCase)) {
                return false;
            }

            scheme = baseUri.Scheme;
            return true;
        }

        private static string NormalizeHref(string href) {
            var trimmed = href.Trim();
            if (trimmed.StartsWith("://", StringComparison.Ordinal)) {
                return "http" + trimmed;
            }
            if (trimmed.StartsWith("www.", StringComparison.OrdinalIgnoreCase)) {
                return "http://" + trimmed;
            }
            return trimmed;
        }

        private static bool TryCreateUriFromText(string text, out Uri uri, out string displayText) {
            uri = null!;
            displayText = text;
            if (string.IsNullOrWhiteSpace(text)) {
                return false;
            }

            var trimmed = text.Trim();
            displayText = trimmed;

            if (trimmed.StartsWith(@"\\", StringComparison.Ordinal)) {
                var normalized = "file://" + trimmed.TrimStart('\\').Replace('\\', '/');
                if (Uri.TryCreate(normalized, UriKind.Absolute, out var parsed) && parsed != null) {
                    uri = parsed;
                    return true;
                }
            }

            var candidate = NormalizeHref(trimmed);
            if (candidate.StartsWith("//", StringComparison.Ordinal)) {
                candidate = Uri.UriSchemeHttps + ":" + candidate;
            }

            if (Uri.TryCreate(candidate, UriKind.Absolute, out var absolute) && absolute != null) {
                uri = absolute;
                return true;
            }

            if (Uri.TryCreate(candidate, UriKind.RelativeOrAbsolute, out var maybe) && maybe != null && maybe.IsAbsoluteUri) {
                uri = maybe;
                return true;
            }

            return false;
        }

        private bool? GetBidiFromDir(IElement element) {
            for (IElement? current = element; current != null; current = current.ParentElement) {
                if (_directionAttributeOverrides.TryGetValue(current, out bool attributeDirection)) {
                    return attributeDirection;
                }
                var style = current.GetAttribute("style");
                if (TryGetDirectionFromStyle(style, out CssDirectionResolution resolution)) {
                    switch (resolution) {
                        case CssDirectionResolution.LeftToRight:
                            return false;
                        case CssDirectionResolution.RightToLeft:
                            return true;
                        case CssDirectionResolution.Inherit:
                            continue;
                        case CssDirectionResolution.Revert:
                            break;
                    }
                }
                var dir = current.GetAttribute("dir");
                if (!string.IsNullOrWhiteSpace(dir)) {
                    if (string.Equals(dir, "rtl", StringComparison.OrdinalIgnoreCase)) {
                        return true;
                    }
                    if (string.Equals(dir, "ltr", StringComparison.OrdinalIgnoreCase)) {
                        return false;
                    }
                }
            }
            return null;
        }

        private static bool TryGetDirectionFromStyle(string? style, out CssDirectionResolution resolution) {
            resolution = default;
            if (string.IsNullOrWhiteSpace(style)) {
                return false;
            }

            CssDirectionResolution? resolved = null;
            for (int priorityPass = 0; priorityPass < 2; priorityPass++) {
                bool important = priorityPass == 1;
                foreach (string part in style!.Split(new[] { ';' }, StringSplitOptions.RemoveEmptyEntries)) {
                    if (!CssStyleMapper.TryParseDeclaration(
                            part,
                            out string name,
                            out string value,
                            out bool declarationIsImportant) ||
                        declarationIsImportant != important ||
                        !name.Equals("direction", StringComparison.OrdinalIgnoreCase)) {
                        continue;
                    }

                    if (value.Equals("rtl", StringComparison.OrdinalIgnoreCase)) {
                        resolved = CssDirectionResolution.RightToLeft;
                    } else if (value.Equals("ltr", StringComparison.OrdinalIgnoreCase) ||
                               value.Equals("initial", StringComparison.OrdinalIgnoreCase)) {
                        resolved = CssDirectionResolution.LeftToRight;
                    } else if (value.Equals("inherit", StringComparison.OrdinalIgnoreCase) ||
                               value.Equals("unset", StringComparison.OrdinalIgnoreCase)) {
                        resolved = CssDirectionResolution.Inherit;
                    } else if (value.Equals("revert", StringComparison.OrdinalIgnoreCase) ||
                               value.Equals("revert-layer", StringComparison.OrdinalIgnoreCase)) {
                        resolved = CssDirectionResolution.Revert;
                    }
                }
            }

            if (!resolved.HasValue) {
                return false;
            }

            resolution = resolved.Value;
            return true;
        }

        private void ApplyBidiIfPresent(IElement element, WordParagraph paragraph) {
            var bidi = GetBidiFromDir(element);
            if (bidi.HasValue) {
                paragraph.BiDi = bidi.Value;
            }
        }
    }
}
