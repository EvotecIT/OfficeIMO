using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using System.Text;

namespace OfficeIMO.Excel {
    internal static class ExcelGridMarkup {
        internal static OfficeXmlNode TerminalExtension(OfficeXmlNode parent) {
            OfficeXmlNode last = parent.LastChild;
            return last.Is(OfficeXmlNamespaces.SpreadsheetML, "extLst") ? last : default;
        }

        internal static int ChildCount(OfficeXmlNode parent) {
            int count = 0;
            foreach (OfficeXmlNode _ in parent.Children()) count++;
            return count;
        }

        internal static OfficeXmlNode CreateInlineString() {
            OfficeXmlTree tree = OfficeXmlTree.Create(new OfficeXmlNamespaces.Table(), OfficeXmlNamespaces.SpreadsheetML, "is", 8);
            return new OfficeXmlNode(tree, tree.Root);
        }

        internal static void AppendInlineText(OfficeXmlNode parent, string value) {
            OfficeXmlNode text = parent.Append(parent.CreateElement(OfficeXmlNamespaces.SpreadsheetML, "t"));
            text.SetAttribute(OfficeXmlNamespaces.Xml, "space", "preserve");
            text.SetInnerText(Utilities.ExcelSanitizer.EncodeXString(value));
        }

        internal static OfficeXmlNode Parse(string xml) {
            byte[] bytes = Encoding.UTF8.GetBytes(xml);
            OfficeXmlTree tree = OfficeXmlTree.Parse(bytes, bytes.Length, new OfficeXmlNamespaces.Table());
            return new OfficeXmlNode(tree, tree.Root);
        }

        internal static void CopyAttributes(OfficeXmlNode source, OfficeXmlNode destination, string except) {
            var namespaces = destination.Tree!.Namespaces;
            foreach (OfficeXmlAttribute attribute in destination.Attributes()) {
                if (attribute.NamespaceUri.Length == 0 && attribute.LocalName == except) continue;
                int namespaceId = attribute.NamespaceUri.Length == 0 ? OfficeXmlNamespaces.None : namespaces.GetId(attribute.NamespaceUri);
                destination.RemoveAttribute(namespaceId, attribute.LocalName);
            }
            foreach (OfficeXmlAttribute attribute in source.Attributes()) {
                if (attribute.NamespaceUri.Length == 0 && attribute.LocalName == except) continue;
                int namespaceId = attribute.NamespaceUri.Length == 0 ? OfficeXmlNamespaces.None : namespaces.GetId(attribute.NamespaceUri);
                destination.SetAttribute(namespaceId, attribute.LocalName, attribute.Value);
            }
        }

        internal static void ClearChildren(OfficeXmlNode parent) {
            for (OfficeXmlNode child = parent.FirstChild; child.Exists;) {
                OfficeXmlNode following = child.NextSibling;
                child.Remove();
                child = following;
            }
        }
    }
}
