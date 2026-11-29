using System.Globalization;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word {
    /// <summary>
    /// Provides serialization helpers for Word elements.
    /// </summary>
    public static class WordXmlExtensions {
        /// <summary>
        /// Returns the raw Open XML string representing the paragraph.
        /// </summary>
        /// <param name="paragraph">Paragraph to convert.</param>
        /// <returns>Outer XML of the underlying Open XML element.</returns>
        public static string ToXml(this WordParagraph paragraph) {
            ArgumentNullException.ThrowIfNull(paragraph);
            OfficeXmlNode element = paragraph.ParagraphNode;
            byte[] markup = element.OuterXmlPreservingMarkup();
            if (element.Tree == null) return Encoding.UTF8.GetString(markup);

            using var input = new MemoryStream(markup, writable: false);
            using XmlReader reader = XmlReader.Create(input, ParagraphReaderSettings());
            return NormalizeMarkup(reader);
        }

        /// <summary>
        /// Creates a <see cref="WordParagraph"/> from the provided XML string and appends it to the document.
        /// </summary>
        /// <param name="document">Target document.</param>
        /// <param name="xml">XML string representing a paragraph.</param>
        /// <returns>The inserted <see cref="WordParagraph"/>.</returns>
        public static WordParagraph AddParagraphFromXml(this WordDocument document, string xml) {
            ArgumentNullException.ThrowIfNull(document);
            ArgumentException.ThrowIfNullOrWhiteSpace(xml);
            using var input = new StringReader(xml);
            using XmlReader reader = XmlReader.Create(input, ParagraphReaderSettings());
            return document.AppendParagraphMarkup(NormalizeMarkup(reader));
        }

        private static XmlReaderSettings ParagraphReaderSettings() => new() {
            DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null
        };

        private static string NormalizeMarkup(XmlReader reader) {
            XElement root = XElement.Load(reader, LoadOptions.PreserveWhitespace);
            foreach (XText text in root.DescendantNodes().OfType<XText>().Where(IsFormattingWhitespace).ToList()) {
                text.Remove();
            }

            using var output = new StringWriter(CultureInfo.InvariantCulture);
            using (XmlWriter writer = XmlWriter.Create(output, new XmlWriterSettings { OmitXmlDeclaration = true, NewLineHandling = NewLineHandling.Entitize })) {
                root.WriteTo(writer);
            }
            return output.ToString();
        }

        private static bool IsFormattingWhitespace(XText text) {
            if (text is XCData || !text.Value.All(character => character is ' ' or '\t' or '\r' or '\n')) return false;
            XElement parent = text.Parent!;
            // WordprocessingML, DrawingML and math use t for text. Word also stores field and revision text in leaves.
            if (parent.Name.LocalName is "t" or "instrText" or "delText" or "delInstrText") return false;
            return parent.AncestorsAndSelf().Select(element => (string?)element.Attribute(XNamespace.Xml + "space"))
                .FirstOrDefault(space => space != null) != "preserve";
        }
    }
}
