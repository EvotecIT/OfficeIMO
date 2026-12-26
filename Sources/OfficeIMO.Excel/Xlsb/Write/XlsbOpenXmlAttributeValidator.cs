using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>Finds attributes that cannot be represented by a native XLSB writer.</summary>
    internal static class XlsbOpenXmlAttributeValidator {
        private const string XmlnsNamespace = "http://www.w3.org/2000/xmlns/";

        internal static OfficeXmlAttribute? FindUnsupported(
            OfficeXmlNode element,
            IEnumerable<string> allowedUnqualifiedNames,
            Func<OfficeXmlAttribute, bool>? allowQualified = null) {
            ArgumentNullException.ThrowIfNull(allowedUnqualifiedNames);

            var allowed = new HashSet<string>(allowedUnqualifiedNames, StringComparer.Ordinal);
            foreach (OfficeXmlAttribute attribute in element.Attributes()) {
                if (string.Equals(attribute.NamespaceUri, XmlnsNamespace, StringComparison.Ordinal)
                    || XlsbEditorMarkup.IsIgnorable(attribute)) continue;
                if (string.Equals(attribute.NamespaceUri, string.Empty, StringComparison.Ordinal)
                    && allowed.Contains(attribute.LocalName)) {
                    continue;
                }
                if (allowQualified?.Invoke(attribute) == true) continue;
                return attribute;
            }
            return null;
        }
    }
}
