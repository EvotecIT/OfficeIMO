using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using System.Text;

namespace OfficeIMO.Excel {
    internal static class ExcelGridMarkup {
        private static readonly OfficeXmlNamespaces.Table DetachedNames = CreateDetachedNames();

        /// <summary>
        /// Creates a row, cell or cell child that belongs to no worksheet yet. Its tree starts from the names worksheet
        /// cells use, so building one registers none of them again.
        /// </summary>
        internal static OfficeXmlNode CreateDetached(string localName, int capacity) {
            OfficeXmlTree tree = OfficeXmlTree.Create(DetachedNames.Copy(), OfficeXmlNamespaces.SpreadsheetML, localName, capacity);
            return new OfficeXmlNode(tree, tree.Root);
        }

        private static OfficeXmlNamespaces.Table CreateDetachedNames() {
            var names = new OfficeXmlNamespaces.Table();
            OfficeXmlTree tree = OfficeXmlTree.Create(names, OfficeXmlNamespaces.SpreadsheetML, "row", 8);
            var row = new OfficeXmlNode(tree, tree.Root);
            foreach (string element in new[] { "c", "f", "v", "is", "t" }) row.CreateElement(OfficeXmlNamespaces.SpreadsheetML, element);
            foreach (string attribute in new[] { "r", "s", "t" }) row.SetAttribute(attribute, "1");
            return names;
        }

        internal static OfficeXmlNode TerminalExtension(OfficeXmlNode parent) {
            OfficeXmlNode last = parent.LastChild;
            return last.Is(OfficeXmlNamespaces.SpreadsheetML, "extLst") ? last : default;
        }

        internal static int ChildCount(OfficeXmlNode parent) {
            int count = 0;
            foreach (OfficeXmlNode _ in parent.Children()) count++;
            return count;
        }

        internal static OfficeXmlNode CreateInlineString() => CreateDetached("is", 8);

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
