using System.Globalization;
using System.Text;
using AngleSharp.Dom;
using OfficeIMO.Drawing;

namespace OfficeIMO.Word.Html {
    internal partial class WordToHtmlConverter {
        /// <summary>
        /// The bullet pictures of a document as CSS. A browser shows a list image at its own size, so each picture is
        /// wrapped in an SVG of the size Word draws it at. A page holds every size once, in a style element; a fragment
        /// and an inserted document have no style element of their own and hold it on the list.
        /// </summary>
        private sealed class HtmlPictureBullets {
            private readonly WordDocument _document;
            private readonly WordHtmlExportOptions _options;
            private readonly bool _inline;
            private readonly Dictionary<int, (string Source, double Width, double Height)?> _pictures = new();
            private readonly Dictionary<(int Id, double Height), string> _keys = new();
            private readonly Dictionary<IElement, string> _lists = new();
            private readonly StringBuilder _css = new();

            internal HtmlPictureBullets(WordDocument document, WordHtmlExportOptions options) {
                _document = document;
                _options = options;
                _inline = options.AltChunkDepth > 0 || options.DocumentOutput.Shell == OfficeHtmlShell.Fragment;
            }

            /// <summary>The key of the paragraph's bullet picture, empty when it has none. A picture that can't be shown is reported once.</summary>
            internal string GetKey(WordParagraph paragraph, WordDocumentTraversal.ListInfo info, ref long embeddedImageBytes) {
                if (info.PictureBulletId is not { } id) return string.Empty;
                if (!_pictures.TryGetValue(id, out (string Source, double Width, double Height)? picture)) {
                    picture = Read(id);
                    if (picture == null) ReportTextFallback(id);
                    _pictures[id] = picture;
                }
                if (picture is not { } found) return string.Empty;
                double fontSize = info.MarkerFontSize ?? paragraph.ParagraphMarkRunView().EffectiveFormatting.FontSize?.ToPoints() ?? 10D;
                (double width, double height) = WordDocumentTraversal.GetPictureBulletSize(fontSize, found.Width, found.Height);
                if (_keys.TryGetValue((id, height), out string? key)) return key;

                string declaration = "list-style-image:url(\"" + CreateSizedPicture(found.Source, width, height) + "\")";
                if (declaration.Length > _options.MaxEmbeddedImageBytes || declaration.Length > _options.MaxTotalEmbeddedImageBytes - embeddedImageBytes) {
                    ReportTextFallback(id);
                    _pictures[id] = null;
                    return string.Empty;
                }
                embeddedImageBytes += declaration.Length;
                key = _inline ? declaration : "word-picture-bullet-" + (_keys.Count + 1).ToString(CultureInfo.InvariantCulture);
                _keys.Add((id, height), key);
                if (!_inline) _css.Append('.').Append(key).Append(" { ").Append(declaration).Append("; }\n");
                return key;
            }

            /// <summary>Shows the picture on a new list. A list below one with a picture would inherit it, so it says when it has none.</summary>
            internal void ApplyToList(IElement list, string key, IEnumerable<IElement> outerLists) {
                _lists[list] = key;
                if (key.Length > 0) Apply(list, key);
                else if (outerLists.Any(outer => _lists.TryGetValue(outer, out string? used) && used.Length > 0)) SetNone(list);
            }

            /// <summary>Shows the picture on one item when it differs from the one of its list, as an item with larger text does.</summary>
            internal void ApplyToItem(IElement item, IElement list, string key) {
                if (!_lists.TryGetValue(list, out string? used) || used == key) return;
                if (key.Length > 0) Apply(item, key);
                else SetNone(item);
            }

            private void Apply(IElement element, string key) {
                if (_inline) AppendStyle(element, key);
                else AppendClass(element, key);
            }

            private void SetNone(IElement element) => AppendStyle(element, "list-style-image:none");

            private static void AppendStyle(IElement element, string declaration) {
                string? style = element.GetAttribute("style");
                SetOutputAttribute(element, "style", string.IsNullOrEmpty(style) ? declaration : style + ";" + declaration, "PictureBullet:style");
            }

            internal void AppendStyles(IDocument htmlDoc, IElement head) {
                if (_css.Length == 0) return;
                IElement style = CreateOutputElement(htmlDoc, "style");
                string css = _css.ToString();
                ReserveOutputCharacters(htmlDoc, GetHtmlEncodedLength(css, attributeValue: false),
                    "Picture bullet CSS exceeds the configured output-character limit before DOM construction.", "PictureBulletCss");
                style.TextContent = css;
                head.AppendChild(style);
            }

            internal void ReportTextFallback(int id) => AddExportDiagnostic(_options, "picture-bullet-text-fallback",
                "Picture bullet " + id.ToString(CultureInfo.InvariantCulture) + " could not be shown and is represented by a text bullet in HTML output.",
                OfficeConversionLossKind.Approximation);

            private (string Source, double Width, double Height)? Read(int id) {
                if (WordDocumentTraversal.ReadPictureBullet(_document, id) is not { } bytes) return null;
                if (!OfficeImageReader.TryIdentifyByContent(bytes, null, out OfficeImageInfo info) || info.Width <= 0 || info.Height <= 0) return null;
                string mime = info.ContentType;
                if (info.Format is OfficeImageFormat.Emf or OfficeImageFormat.Wmf &&
                    OfficeMetafileSvgConverter.TryConvert(bytes, out byte[] svg, out string? _, default)) {
                    bytes = svg;
                    mime = "image/svg+xml";
                }
                return !OfficeImageInfo.IsBrowserPreviewSafeContentType(mime) ? null : (Base64DataUri("data:" + mime + ";base64,", bytes), info.Width, info.Height);
            }

            private static string CreateSizedPicture(string source, double width, double height) {
                string w = width.ToString("0.###", CultureInfo.InvariantCulture), h = height.ToString("0.###", CultureInfo.InvariantCulture);
                return Base64DataUri("data:image/svg+xml;base64,", Encoding.UTF8.GetBytes(
                    "<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"" + w + "pt\" height=\"" + h + "pt\" viewBox=\"0 0 " + w + " " + h +
                    "\"><image width=\"" + w + "\" height=\"" + h + "\" preserveAspectRatio=\"none\" href=\"" + source + "\"/></svg>"));
            }
        }
    }
}
