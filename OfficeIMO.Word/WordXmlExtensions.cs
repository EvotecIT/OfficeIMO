using System.Globalization;
using System.Text;
using System.Xml;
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
            DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, IgnoreWhitespace = true
        };

        private static string NormalizeMarkup(XmlReader reader) {
            using var output = new StringWriter(CultureInfo.InvariantCulture);
            using (XmlWriter writer = XmlWriter.Create(output, new XmlWriterSettings { OmitXmlDeclaration = true, NewLineHandling = NewLineHandling.Entitize })) {
                reader.MoveToContent();
                writer.WriteNode(reader, defattr: false);
            }
            while (reader.Read()) { }
            return output.ToString();
        }
    }
}
