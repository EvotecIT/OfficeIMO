using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    internal static partial class PowerPointUtils {
        // Drawing and section edits keep comments and processing instructions in order when moving nodes.
        internal static OfficeXmlNode NextNode(this OfficeXmlNode element) =>
            element.Tree is { } tree ? new OfficeXmlNode(tree, tree.NextSiblingOf(element.Node))
                : default;

        internal static List<OfficeXmlNode> ChildNodes(this OfficeXmlNode element) {
            var children = new List<OfficeXmlNode>();
            if (element.Tree is { } tree) {
                for (int child = tree.FirstChildOf(element.Node); child != OfficeXmlTree.NoNode; child = tree.NextSiblingOf(child)) {
                    children.Add(new OfficeXmlNode(tree, child));
                }
            }
            return children;
        }

        internal static void RemoveAllChildren(this OfficeXmlNode element) {
            if (element.Tree is { } tree) {
                for (int child = tree.FirstChildOf(element.Node); child != OfficeXmlTree.NoNode; child = tree.FirstChildOf(element.Node)) {
                    tree.Remove(child);
                }
            }
        }
    }
}
