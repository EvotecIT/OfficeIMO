using System.Globalization;
using System.Text;
using AngleSharp.Dom;
using OfficeIMO.Drawing;

namespace OfficeIMO.Word.Html {
    internal partial class WordToHtmlConverter {
        /// <summary>
        /// The bullet pictures of a document as CSS. A browser shows a list image at its own size, so each picture is
        /// wrapped in an SVG of the size Word draws it at. A page holds every size once, in a style element; a fragment
        /// and an inserted document have no style element of their own and hold it on each list.
        /// </summary>
        private sealed class HtmlPictureBullets {
            private readonly WordDocument _document;
            private readonly WordHtmlExportOptions _options;
            private readonly bool _inline;
            private readonly Dictionary<int, (string Source, double Width, double Height, string? Omitted)?> _pictures = new();
            private readonly Dictionary<(int Id, double Height), SizedPicture> _sizes = new();
            private readonly Dictionary<IElement, SizedPicture?> _shown = new();
            private readonly HashSet<int> _reported = new();
            private readonly HashSet<int> _reportedOmissions = new();
            private readonly StringBuilder _css = new();
            private int _classes;

            internal HtmlPictureBullets(WordDocument document, WordHtmlExportOptions options) {
                _document = document;
                _options = options;
                _inline = options.AltChunkDepth > 0 || options.DocumentOutput.Shell == OfficeHtmlShell.Fragment;
            }

            /// <summary>One picture at one size, as the class or, without a style element, the declaration that shows it.</summary>
            /// <remarks>Both are only written once the picture fits the image limits, so sizes that do not fit take no memory.</remarks>
            internal sealed class SizedPicture {
                internal int Id;
                internal string Source = string.Empty;
                internal double Width, Height;
                internal string? Omitted;
                internal string? Declaration;
                internal long Bytes;
                internal string? Class;
            }

            /// <summary>The bullet picture of a paragraph at its size, or null when it has none that can be shown.</summary>
            internal SizedPicture? Find(WordParagraph paragraph, WordDocumentTraversal.ListInfo info) {
                if (info.PictureBulletId is not { } id) return null;
                if (!_pictures.TryGetValue(id, out (string Source, double Width, double Height, string? Omitted)? picture)) {
                    picture = Read(id);
                    _pictures[id] = picture;
                }
                if (picture is not { } found || found.Source.Length > _options.MaxEmbeddedImageBytes) {
                    ReportTextFallback(id);
                    return null;
                }
                double fontSize = info.MarkerFontSize ?? paragraph.ParagraphMarkRunView().EffectiveFormatting.FontSize?.ToPoints() ?? 10D;
                (double width, double height) = WordDocumentTraversal.GetPictureBulletSize(fontSize, found.Width, found.Height);
                if (_sizes.TryGetValue((id, height), out SizedPicture? sized)) return sized;
                sized = new SizedPicture {
                    Id = id, Source = found.Source, Width = width, Height = height, Omitted = found.Omitted,
                    // The data URI is ASCII, so its length is its size.
                    Bytes = CreateSizedPicture(string.Empty, width, height).LongLength + found.Source.Length
                };
                _sizes.Add((id, height), sized);
                return sized;
            }

            /// <summary>
            /// Shows the picture on a new list. A list below a list or an item with a picture would inherit it, so it says
            /// when it has none.
            /// </summary>
            internal void ApplyToList(IElement list, SizedPicture? picture, IEnumerable<IElement> enclosing, ref long embeddedImageBytes) {
                if (picture != null && !TryShow(list, picture, ref embeddedImageBytes)) picture = null;
                _shown[list] = picture;
                if (picture == null && enclosing.Any(outer => _shown.TryGetValue(outer, out SizedPicture? used) && used != null)) SetNone(list);
            }

            /// <summary>Shows the picture on one item when it differs from the one of its list, as an item with larger text does.</summary>
            internal void ApplyToItem(IElement item, IElement list, SizedPicture? picture, ref long embeddedImageBytes) {
                if (!_shown.TryGetValue(list, out SizedPicture? used) || used == picture) return;
                if (picture != null && TryShow(item, picture, ref embeddedImageBytes)) _shown[item] = picture;
                else if (used != null) SetNone(item);
            }

            private bool TryShow(IElement element, SizedPicture picture, ref long embeddedImageBytes) {
                // A class is written once however many lists use it; a declaration is written every time.
                if (picture.Class == null) {
                    if (picture.Bytes > _options.MaxEmbeddedImageBytes || picture.Bytes > _options.MaxTotalEmbeddedImageBytes - embeddedImageBytes) {
                        ReportTextFallback(picture.Id);
                        return false;
                    }
                    embeddedImageBytes += picture.Bytes;
                    if (picture.Omitted != null && _reportedOmissions.Add(picture.Id)) ReportMetafileOmission(_options, picture.Omitted);
                    string declaration = picture.Declaration ?? "list-style-image:url(\"" +
                        Base64DataUri("data:image/svg+xml;base64,", CreateSizedPicture(picture.Source, picture.Width, picture.Height)) + "\")";
                    if (_inline) {
                        picture.Declaration = declaration;
                        AppendStyle(element, declaration);
                        return true;
                    }
                    picture.Class = "word-picture-bullet-" + (++_classes).ToString(CultureInfo.InvariantCulture);
                    _css.Append('.').Append(picture.Class).Append(" { ").Append(declaration).Append("; }\n");
                }
                AppendClass(element, picture.Class);
                return true;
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

            /// <summary>Reports once per picture that a text bullet stands in for it.</summary>
            internal void ReportTextFallback(int id) {
                if (_reported.Add(id))
                    AddExportDiagnostic(_options, "picture-bullet-text-fallback",
                        "Picture bullet " + id.ToString(CultureInfo.InvariantCulture) + " could not be shown and is represented by a text bullet in HTML output.",
                        OfficeConversionLossKind.Approximation);
            }

            private (string Source, double Width, double Height, string? Omitted)? Read(int id) {
                if (WordDocumentTraversal.ReadPictureBullet(_document, id) is not { } bytes) return null;
                if (!OfficeImageReader.TryIdentifyByContent(bytes, null, out OfficeImageInfo info) || info.Width <= 0 || info.Height <= 0) return null;
                string mime = info.ContentType;
                string? omitted = null;
                if (info.Format is OfficeImageFormat.Emf or OfficeImageFormat.Wmf &&
                    OfficeMetafileSvgConverter.TryConvert(bytes, out byte[] svg, out omitted, default)) {
                    bytes = svg;
                    mime = "image/svg+xml";
                } else if (!OfficeImageInfo.IsBrowserPreviewSafeContentType(mime)) return null;
                return (Base64DataUri("data:" + mime + ";base64,", bytes), info.Width, info.Height, omitted);
            }

            private static byte[] CreateSizedPicture(string source, double width, double height) {
                string w = width.ToString("0.###", CultureInfo.InvariantCulture), h = height.ToString("0.###", CultureInfo.InvariantCulture);
                return Encoding.UTF8.GetBytes(
                    "<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"" + w + "pt\" height=\"" + h + "pt\" viewBox=\"0 0 " + w + " " + h +
                    "\"><image width=\"" + w + "\" height=\"" + h + "\" preserveAspectRatio=\"none\" href=\"" + source + "\"/></svg>");
            }
        }
    }
}
