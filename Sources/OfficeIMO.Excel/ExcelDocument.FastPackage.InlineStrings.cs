using System.Text;
using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private static bool TryAppendPlainInlineString(StringBuilder builder, OfficeXmlNode inline) {
            OfficeXmlNode text = inline.FirstChild;
            if (inline.HasAttributes || !text.Is(OfficeXmlNamespaces.SpreadsheetML, "t") || text.NextSibling.Exists) return false;

            string? space = text.Attribute(OfficeXmlNamespaces.Xml, "space");
            foreach (OfficeXmlAttribute attribute in text.Attributes()) {
                if (attribute.NamespaceUri != "http://www.w3.org/XML/1998/namespace" || attribute.LocalName != "space") return false;
            }
            if (space is not (null or "preserve" or "default")) return false;
            AppendPlainInlineString(builder, text.InnerText, space);
            return true;
        }

        private static void AppendPlainInlineString(StringBuilder builder, string value, string? space) {
            // Keep XmlWriter's character validation; direct emission must not accept
            // malformed UTF-16 or XML control characters that OuterXml would reject.
            XmlConvert.VerifyXmlChars(value);
            builder.Append("<is><t");
            if (space != null) {
                builder.Append(" xml:space=\"").Append(space).Append('"');
            }
            builder.Append('>');
            AppendXmlEscaped(builder, value);
            builder.Append("</t></is>");
        }
    }
}
