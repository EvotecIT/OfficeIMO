using System.Globalization;
using System.Xml.Linq;

namespace OfficeIMO.Visio {
    internal sealed partial class VisioLegacyBinaryCodec {
        private XElement ReadMaster(VisioBinaryContainer.Node node, Dictionary<uint, (string Local, string Universal)> names) {
            var master = new XElement(Ns + "Master", Id(node.Id));
            Name(master, names, node.Id, "Master-" + node.Id);
            var members = new Dictionary<uint, (string, string)>();
            var shapes = new List<ShapeEntry>();
            List<uint>? order = null;
            foreach (var child in node.Children) {
                if (child.Type == 0x46) {
                    var sheet = Chunks(child);
                    order = MemberOrder(sheet);
                    members = MemberNames(sheet);
                    master.Add(ReadSheet(sheet, "PageSheet", child.Id));
                }
                else if (child.Type is 0x47 or 0x48 or 0x4d or 0x4e)
                    shapes.Add(ReadShape(Chunks(child), child.Id));
            }
            master.Add(AssembleShapes(shapes, order, members));
            foreach (var entry in shapes) {
                int[] rows = entry.Xml.Elements(Ns + "Geom").Select(OutlineRows).ToArray();
                _masterRows[(node.Id, entry.Id)] = rows;
                if (entry.Parent is 0 or uint.MaxValue && !_masterRows.ContainsKey((node.Id, uint.MaxValue))) _masterRows.Add((node.Id, uint.MaxValue), rows);
            }
            return master;
        }

        private XElement ReadPage(VisioBinaryContainer.Node node, Dictionary<uint, (string Local, string Universal)> names) {
            var chunks = Chunks(node);
            var page = new XElement(Ns + "Page", Id(node.Id), new XAttribute("Background", (node.Format & 1) == 0 ? "1" : "0"));
            Name(page, names, node.Id, "Page-" + (node.Id + 1));
            var members = new Dictionary<uint, (string, string)>();
            var shapes = new List<ShapeEntry>();
            int sheetStart = -1;
            List<uint>? order = null;
            for (int i = 0; i < chunks.Count; i++) {
                var chunk = chunks[i];
                if (chunk.Type == 0x15) {
                    uint background = chunk.U32(8);
                    if (background != uint.MaxValue) page.SetAttributeValue("BackPage", background);
                } else if (chunk.Type == 0x46) sheetStart = i;
                else if (chunk.Type is 0x47 or 0x48 or 0x4d or 0x4e) {
                    if (sheetStart >= 0) {
                        var sheet = chunks.GetRange(sheetStart, i - sheetStart);
                        order = MemberOrder(sheet);
                        members = MemberNames(sheet);
                        page.Add(ReadSheet(sheet, "PageSheet", 0));
                        sheetStart = -1;
                    }
                    int end = i + 1;
                    while (end < chunks.Count && chunks[end].Type is not (0x47 or 0x48 or 0x4d or 0x4e)) end++;
                    shapes.Add(ReadShape(chunks.GetRange(i, end - i), chunk.Id));
                    i = end - 1;
                }
            }
            if (sheetStart >= 0) page.Add(ReadSheet(chunks.GetRange(sheetStart, chunks.Count - sheetStart), "PageSheet", 0));
            page.Add(AssembleShapes(shapes, order, members));
            return page;
        }

        private ShapeEntry ReadShape(List<VisioBinaryChunks.Chunk> chunks, uint pointerId) {
            var header = chunks.FirstOrDefault(chunk => chunk.Type is 0x47 or 0x48 or 0x4d or 0x4e);
            if (header.Length == 0) throw new InvalidDataException("Binary Visio shape header is missing.");
            uint id = header.Id == uint.MaxValue ? pointerId : header.Id;
            uint parent = header.U32(10), master = header.U32(18), masterShape = header.U32(26);
            Item();
            var shape = ReadSheet(chunks, "Shape", id);
            shape.SetAttributeValue("Type", header.Type == 0x47 ? "Group" : header.Type == 0x4e ? "Foreign" : "Shape");
            if (master != uint.MaxValue) shape.SetAttributeValue("Master", master);
            if (masterShape != uint.MaxValue) shape.SetAttributeValue("MasterShape", masterShape);
            if (master == uint.MaxValue && shape.Element(Ns + "XForm1D") != null && shape.Element(Ns + "TextXForm") == null &&
                shape.Element(Ns + "XForm") is XElement box) {
                // A line without its own text block has its text on the line, turned with it.
                double width = (double)box.Element(Ns + "Width")!, height = (double)box.Element(Ns + "Height")!;
                box.AddAfterSelf(new XElement(Ns + "TextXForm", Cell("TxtPinX", width / 2D), Cell("TxtPinY", height / 2D), Cell("TxtWidth", width),
                    Cell("TxtHeight", height), Cell("TxtLocPinX", width / 2D), Cell("TxtLocPinY", height / 2D), Cell("TxtAngle", 0D)));
            }
            if (_masterRows.TryGetValue((master, masterShape), out int[]? masterRows)) DeleteMasterRows(shape, masterRows);
            ApplyStyleReferences(shape, header);
            return new ShapeEntry(id, parent, shape, header.Type == 0x47 ? MemberOrder(chunks) : null, header.Type == 0x47 ? MemberNames(chunks) : null);
        }

        /// <summary>The shapes of a page or group from back to front.</summary>
        private static List<uint>? MemberOrder(List<VisioBinaryChunks.Chunk> chunks) {
            int list = chunks.FindIndex(chunk => chunk.Type == 0x65);
            return list < 0 ? null : chunks.Skip(list + 1).TakeWhile(chunk => chunk.Type == 0x83).Select(chunk => chunk.U32(0)).ToList();
        }

        private static void Arrange(XElement shapes, List<uint>? order) {
            if (order == null || order.Count < 2) return;
            var positions = new Dictionary<string, int>();
            foreach (uint id in order) {
                string key = id.ToString(CultureInfo.InvariantCulture);
                if (!positions.ContainsKey(key)) positions.Add(key, positions.Count);
            }
            shapes.ReplaceNodes(shapes.Elements().OrderBy(shape => positions.TryGetValue((string)shape.Attribute("ID")!, out int position) ? position : int.MaxValue).ToList());
        }

        private XElement AssembleShapes(List<ShapeEntry> entries, List<uint>? order, Dictionary<uint, (string Local, string Universal)> names) {
            var result = new XElement(Ns + "Shapes");
            var byId = new Dictionary<uint, ShapeEntry>();
            foreach (var entry in entries) {
                if (byId.ContainsKey(entry.Id)) throw new InvalidDataException("Binary Visio contains duplicate shape identities.");
                byId.Add(entry.Id, entry);
            }
            foreach (var entry in entries) {
                int depth = 0;
                uint current = entry.Parent;
                var visited = new HashSet<uint> { entry.Id };
                while (current != 0 && current != uint.MaxValue) {
                    if (!visited.Add(current)) throw new InvalidDataException("Binary Visio shape hierarchy contains a cycle.");
                    if (++depth > _options.MaxDepth) throw new OfficeLimitExceededException(OfficeLimitOwners.Visio, "MaxDepth", _options.MaxDepth, message: "Binary Visio shape nesting budget exceeded.");
                    if (!byId.TryGetValue(current, out ShapeEntry? parent)) throw new InvalidDataException("Binary Visio shape parent is missing.");
                    if ((string?)parent.Xml.Attribute("Type") != "Group") throw new InvalidDataException("Binary Visio shape parent is not a group.");
                    current = parent.Parent;
                }
                if (entry.Parent == 0 || entry.Parent == uint.MaxValue) { Name(entry.Xml, names, entry.Id); result.Add(entry.Xml); }
                else {
                    XElement parent = byId[entry.Parent].Xml;
                    if (byId[entry.Parent].MemberNames is { } memberNames) Name(entry.Xml, memberNames, entry.Id);
                    XElement? children = parent.Element(Ns + "Shapes");
                    if (children == null) { children = new XElement(Ns + "Shapes"); parent.Add(children); }
                    children.Add(entry.Xml);
                }
            }
            Arrange(result, order);
            foreach (var entry in entries) if (entry.Xml.Element(Ns + "Shapes") is XElement members) Arrange(members, entry.Members);
            return result;
        }

        private static void ApplyStyleReferences(XElement sheet, VisioBinaryChunks.Chunk header) {
            foreach (var pair in new[] { ("FillStyle", header.Type == 0x4a ? 42 : 34), ("LineStyle", header.Type == 0x4a ? 34 : 42), ("TextStyle", 50) }) {
                uint value = header.U32(pair.Item2);
                if (value != uint.MaxValue) sheet.SetAttributeValue(pair.Item1, value.ToString(CultureInfo.InvariantCulture));
            }
        }

        private sealed class ShapeEntry {
            internal ShapeEntry(uint id, uint parent, XElement xml, List<uint>? members, Dictionary<uint, (string Local, string Universal)>? memberNames) {
                Id = id; Parent = parent; Xml = xml; Members = members; MemberNames = memberNames;
            }
            internal uint Id { get; }
            internal uint Parent { get; }
            internal XElement Xml { get; }
            internal List<uint>? Members { get; }
            internal Dictionary<uint, (string Local, string Universal)>? MemberNames { get; }
        }
    }
}
