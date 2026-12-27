using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public partial class WordDocument {
        private static readonly OfficeXmlChildOrder FontChildOrder = WordXml.ChildOrder(WordXml.W,
            "altName", "panose1", "charset", "family", "notTrueType", "pitch", "sig",
            "embedRegular", "embedBold", "embedItalic", "embedBoldItalic");
        /// <summary>
        /// Embeds a font into the document.
        /// </summary>
        /// <param name="fontPath">Path to a TrueType/OpenType font file.</param>
        /// <remarks>
        /// The font's OS/2 fsType embedding permission is checked first. Fonts whose licence forbids embedding (Restricted
        /// License without Preview &amp; Print or Editable) or permits only bitmap embedding are refused; Preview &amp; Print,
        /// Editable and Installable fonts are embedded. In a collection, every face must allow embedding.
        /// </remarks>
        /// <exception cref="ArgumentException">The font's embedding permission forbids embedding it.</exception>
        public void EmbedFont(string fontPath) {
            if (string.IsNullOrEmpty(fontPath)) throw new ArgumentNullException(nameof(fontPath));
            if (!File.Exists(fontPath)) throw new FileNotFoundException($"Font file '{fontPath}' doesn't exist.", fontPath);
            byte[] fontData = File.ReadAllBytes(fontPath);
            OfficeIMO.Drawing.OfficeFontEmbeddingPermissions.EnsureFileEmbeddingAllowed(fontData, nameof(fontPath));

            if (FileOpenAccess == FileAccess.Read) throw new InvalidOperationException("A read-only document cannot embed a font.");
            WordPartView main = WordPackageView.For(this).Main ?? throw new InvalidOperationException("Main document part is missing.");
            WordPartView fontTable = main.EnsureFontTablePart();
            OfficeXmlNode root = fontTable.RootNamed(WordXml.W, "fonts");
            if (root.IsNone) throw new InvalidDataException("The font table has no WordprocessingML fonts root.");

            string fontName = Path.GetFileNameWithoutExtension(fontPath);
            string relationshipId = fontTable.AddTrueTypeFont(fontData);
            OfficeXmlNode font = root.ModelChildren("font").FirstOrDefault(candidate =>
                string.Equals(candidate.WAttr("name"), fontName, StringComparison.OrdinalIgnoreCase));
            if (font.IsNone) {
                font = root.Append(root.CreateElement(WordXml.W, "font"));
                font.SetAttribute(WordXml.W, "name", fontName);
            }
            WordXmlEdits.ReplaceChild(font, "embedRegular", FontChildOrder).SetAttribute(WordXml.R, "id", relationshipId);
        }

        /// <summary>Describes a font in the font table, so that programs without it choose a similar one. An existing entry stays as it is.</summary>
        internal void DescribeFont(string name, string? alternate, string? family, string? pitch) {
            if (string.IsNullOrWhiteSpace(name) || WordPackageView.For(this).Main is not { } main) return;
            OfficeXmlNode root = main.EnsureFontTablePart().RootNamed(WordXml.W, "fonts");
            if (root.IsNone || root.ModelChildren("font").Any(font => string.Equals(font.WAttr("name"), name, StringComparison.OrdinalIgnoreCase))) return;
            OfficeXmlNode entry = root.Append(root.CreateElement(WordXml.W, "font"));
            entry.SetAttribute(WordXml.W, "name", name);
            if (alternate != null) WordXmlEdits.ReplaceChild(entry, "altName", FontChildOrder, alternate);
            if (family != null) WordXmlEdits.ReplaceChild(entry, "family", FontChildOrder, family);
            if (pitch != null) WordXmlEdits.ReplaceChild(entry, "pitch", FontChildOrder, pitch);
        }

        /// <summary>
        /// Embeds a font and adds a paragraph style to this document that uses it.
        /// </summary>
        /// <param name="fontPath">Path to a TrueType/OpenType font file.</param>
        /// <param name="styleId">Identifier of the paragraph style. An existing style with this identifier is updated to use the font.</param>
        /// <param name="styleName">Optional friendly name for a new style.</param>
        /// <returns>The paragraph style that uses the embedded font.</returns>
        /// <exception cref="ArgumentException">The font's embedding permission forbids embedding it, or the style cannot be used.</exception>
        public WordStyle EmbedFont(string fontPath, string styleId, string? styleName = null) {
            ArgumentException.ThrowIfNullOrWhiteSpace(styleId);
            WordStyle? existing = Styles.FindById(styleId);
            if (existing != null && existing.Type != WordStyleType.Paragraph) {
                throw new ArgumentException($"'{styleId}' is a {existing.Type.ToString().ToLowerInvariant()} style, not a paragraph style.", nameof(styleId));
            }
            // Check the new style's name first, so a rejected style leaves the font table unchanged.
            string newName = string.IsNullOrWhiteSpace(styleName) ? styleId : styleName!;
            if (existing == null && Styles.FindByName(newName) != null) {
                throw new ArgumentException($"The document already has a style named '{newName}'.", nameof(styleName));
            }
            EmbedFont(fontPath);
            WordStyle style = existing ?? Styles.AddParagraphStyle(styleId, styleName);
            style.FontFamily = Path.GetFileNameWithoutExtension(fontPath);
            return style;
        }
    }
}
