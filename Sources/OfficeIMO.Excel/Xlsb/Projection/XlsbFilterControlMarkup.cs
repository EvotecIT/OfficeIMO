using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.Excel.Xlsb.Biff12;

namespace OfficeIMO.Excel.Xlsb.Projection {
    /// <summary>What the markup of slicers, timelines and their caches refers to.</summary>
    internal static class XlsbFilterControlMarkup {
        private const string Drawing = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing", Graphics = "http://schemas.openxmlformats.org/drawingml/2006/main";

        /// <summary>
        /// Gives the pivot tables of a slicer or timeline cache other tab numbers. Those without a new number go. Returns how
        /// many are left.
        /// </summary>
        internal static int MapPivotTables(OfficeXmlNode cache, Func<uint, string, uint?> map) {
            int left = 0;
            foreach (OfficeXmlNode table in Children(cache, "pivotTables").SelectMany(static tables => tables.Children().ToList()).ToList()) {
                if (table.UInt32Attribute("tabId") is uint tab && Text(table, "name") is { } name && map(tab, name) is uint mapped) {
                    if (mapped != tab) table.SetUInt32Attribute("tabId", mapped);
                    left++;
                } else {
                    table.Remove();
                }
            }
            return left;
        }

        /// <summary>The table and the id of its column that a slicer cache filters.</summary>
        internal static (uint Table, uint Column)? TableColumn(OfficeXmlNode cache) {
            foreach (OfficeXmlNode item in Children(cache, "extLst").SelectMany(static list => list.Children().ToList()).SelectMany(static extension => extension.Children().ToList())) {
                if (item.Is(XlsbFilterControlKind.Excel2013, "tableSlicerCache") && item.UInt32Attribute("tableId") is uint table && item.UInt32Attribute("column") is uint column) return (table, column);
            }
            return null;
        }

        /// <summary>The name attribute, or another text attribute, of a cache, slicer or timeline.</summary>
        internal static string? Text(OfficeXmlNode node, string attribute) => node.Attribute(attribute) is string text ? ExcelSanitizer.DecodeXString(text) : null;

        /// <summary>
        /// Removes the drawing objects that show a slicer or timeline which <paramref name="keeps"/> doesn't know. Returns null
        /// when all of them stay.
        /// </summary>
        /// <param name="drawing">The drawing part.</param>
        /// <param name="keeps">Whether a timeline (true) or slicer (false) with this name exists.</param>
        internal static byte[]? RemoveFrames(byte[] drawing, Func<bool, string, bool> keeps) {
            // Most drawings have none, so look for the namespaces before parsing. The search only finds UTF-8 text.
            if (IsUtf8(drawing) && IndexOf(drawing, ExcelDocument.SlicerGraphicDataUri) < 0 && IndexOf(drawing, ExcelDocument.TimelineGraphicDataUri) < 0) return null;
            OfficeXmlTree tree = OfficeXmlTree.Parse(drawing, drawing.Length, new OfficeXmlNamespaces.Table());
            var root = new OfficeXmlNode(tree, tree.Root);
            var items = new HashSet<OfficeXmlNode>();
            foreach (OfficeXmlNode frame in Descendants(root, Drawing, "graphicFrame")) {
                OfficeXmlNode data = frame.Child(Graphics, "graphic").Child(Graphics, "graphicData");
                OfficeXmlNode timeline = data.Child(ExcelDocument.TimelineGraphicDataUri, "timeslicer"), control = timeline.Exists ? timeline : data.Child(ExcelDocument.SlicerGraphicDataUri, "slicer");
                if (control.IsNone || Text(control, "name") is { } name && keeps(timeline.Exists, name)) continue;
                // The object with its position, or its place in a group together with the picture for older versions.
                OfficeXmlNode item = frame;
                while (item.Parent != root && item.Parent.LocalName != "grpSp") item = item.Parent;
                items.Add(item); // One object can hold more than one frame.
            }
            foreach (OfficeXmlNode item in items) item.Remove();
            return items.Count != 0 ? CreatePart(root) : null;
        }

        internal static byte[] CreatePart(OfficeXmlNode root) {
            using var output = new MemoryStream();
            byte[] declaration = Encoding.UTF8.GetBytes("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n"), markup = root.OuterXmlPreservingMarkup();
            output.Write(declaration, 0, declaration.Length);
            output.Write(markup, 0, markup.Length);
            return output.ToArray();
        }

        private static List<OfficeXmlNode> Descendants(OfficeXmlNode root, string space, string name) {
            var found = new List<OfficeXmlNode>();
            var pending = new Stack<OfficeXmlNode>();
            pending.Push(root);
            while (pending.Count != 0) {
                foreach (OfficeXmlNode child in pending.Pop().Children()) {
                    if (child.Is(space, name)) found.Add(child);
                    else pending.Push(child);
                }
            }
            return found;
        }

        private static IEnumerable<OfficeXmlNode> Children(OfficeXmlNode parent, string name) =>
            parent.Children().ToList().Where(child => child.LocalName == name && child.NamespaceUri == parent.NamespaceUri);

        // UTF-16 and UTF-32 start with a byte order mark or have a zero among the first two bytes.
        private static bool IsUtf8(byte[] data) => data.Length < 2 || data[0] is not (0 or 0xFE or 0xFF) && data[1] != 0;

        private static int IndexOf(byte[] data, string text) => data.AsSpan().IndexOf(Encoding.UTF8.GetBytes(text));
    }
}
