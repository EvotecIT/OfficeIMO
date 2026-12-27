using System.Globalization;
using System.Text;
using System.Xml.Linq;

namespace OfficeIMO.Visio {
    internal sealed partial class VisioLegacyBinaryCodec {
        private XElement ReadSheet(List<VisioBinaryChunks.Chunk> chunks, string kind, uint id) {
            var sheet = new XElement(Ns + kind, Id(id));
            XElement? geometry = null;
            int pictureKind = 0, geometries = 0, outlineRows = 0;
            bool hidden = false, hasPicture = false;
            var names = new Dictionary<uint, string>();
            var fields = new SortedDictionary<uint, string>();
            var points = new Dictionary<uint, VisioBinaryChunks.Chunk>();
            var characterRuns = new List<uint>();
            var paragraphs = new List<uint>();
            string? source = null;
            uint list = 0;
            var rowNames = new Dictionary<uint, (string, string)>();
            foreach (var chunk in chunks) {
                if (chunk.Type == 0x2d) names[chunk.Id] = Text(chunk.Text(0));
                else if (chunk.Type == 0xd1) points[chunk.Id] = chunk;
            }
            foreach (var chunk in chunks) {
                _token.ThrowIfCancellationRequested();
                switch (chunk.Type) {
                    // The rows of a list have their names in front of them.
                    case UserCellList: case ShapeDataList: case 0x64: case 0x6b: case 0x6c: case 0x6e: case 0x6f: case 0x70: case 0x71: case 0x72: case 0x73: case 0x76:
                        list = chunk.Type;
                        rowNames.Clear();
                        if (list is not (UserCellList or ShapeDataList or 0x6c)) Unmapped(chunk.Type);
                        if (list == 0x6c) geometry = NewGeometry();
                        break;
                    case NameList:
                        if (list is UserCellList or ShapeDataList) ReadNameList(chunk, rowNames);
                        break;
                    case 0xb4:
                        if (list == UserCellList && ReadUserCell(chunk, rowNames, names) is { } user) sheet.Add(user);
                        else Unmapped(chunk.Type);
                        break;
                    case 0xb6: sheet.Add(ReadShapeData(chunk, rowNames, names)); break;
                    case 0x9b: case 0x9c:
                        string[] transforms = chunk.Type == 0x9b
                            ? new[] { "PinX", "PinY", "Width", "Height", "LocPinX", "LocPinY", "Angle" }
                            : new[] { "TxtPinX", "TxtPinY", "TxtWidth", "TxtHeight", "TxtLocPinX", "TxtLocPinY", "TxtAngle" };
                        var xform = new XElement(Ns + (chunk.Type == 0x9b ? "XForm" : "TextXForm"));
                        for (int index = 0; index < transforms.Length; index++) xform.Add(Cell(transforms[index], chunk.Number(1 + index * 9)));
                        if (chunk.Type == 0x9b) xform.Add(Cell("FlipX", chunk.Byte(63)), Cell("FlipY", chunk.Byte(64)));
                        sheet.Add(xform); break;
                    case 0x9d:
                        sheet.Add(new XElement(Ns + "XForm1D", Cell("BeginX", chunk.Number(1)), Cell("BeginY", chunk.Number(10)),
                            Cell("EndX", chunk.Number(19)), Cell("EndY", chunk.Number(28)))); break;
                    case 0x92 when kind != "PageSheet": break; // Style sheets hold an empty copy.
                    case 0x92:
                        double width = chunk.Number(1), height = chunk.Number(10), pageScale = chunk.Number(37), drawingScale = chunk.Number(46);
                        if (width <= 0 || height <= 0 || pageScale <= 0 || drawingScale <= 0)
                            throw new InvalidDataException("Binary Visio page size and scale must be positive.");
                        sheet.Add(new XElement(Ns + "PageProps", Cell("PageWidth", width), Cell("PageHeight", height),
                            Cell("ShdwOffsetX", chunk.Number(19)), Cell("ShdwOffsetY", chunk.Number(28)),
                            new XElement(Ns + "PageScale", new XAttribute("Unit", "IN"), OfficeIMO.Core.Internal.OfficeRoundTripText.Format(pageScale, CultureInfo.InvariantCulture)),
                            new XElement(Ns + "DrawingScale", new XAttribute("Unit", "IN"), OfficeIMO.Core.Internal.OfficeRoundTripText.Format(drawingScale, CultureInfo.InvariantCulture)))); break;
                    case 0x85:
                        sheet.Add(new XElement(Ns + "Line", Cell("LineWeight", chunk.Number(1)), Cell("LineColor", Color(chunk, 10)),
                            Cell("LineColorTrans", chunk.Byte(13) / 255D),
                            Cell("LinePattern", chunk.Byte(14)),
                            Cell("Rounding", chunk.Number(16)), Cell("EndArrowSize", chunk.Byte(24)), Cell("BeginArrow", chunk.Byte(25)), Cell("EndArrow", chunk.Byte(26)),
                            Cell("LineCap", chunk.Byte(27)), Cell("BeginArrowSize", chunk.Byte(28)))); break;
                    case 0x86:
                        bool indexed = Enumerable.Range(1, 4).Concat(Enumerable.Range(6, 4)).All(offset => chunk.Byte(offset) == 0);
                        sheet.Add(new XElement(Ns + "Fill",
                            Cell("FillForegnd", indexed ? chunk.Byte(0).ToString(CultureInfo.InvariantCulture) : Color(chunk, 1)),
                            Cell("FillBkgnd", indexed ? chunk.Byte(5).ToString(CultureInfo.InvariantCulture) : Color(chunk, 6)),
                            Cell("FillForegndTrans", chunk.Byte(4) / 255D), Cell("FillBkgndTrans", chunk.Byte(9) / 255D),
                            Cell("FillPattern", chunk.Byte(10))));
                        // Records of earlier versions end before the shadow.
                        if (chunk.Length >= 41) sheet.Elements(Ns + "Fill").Last().Add(
                            Cell("ShdwForegnd", Enumerable.Range(12, 4).All(offset => chunk.Byte(offset) == 0) ? chunk.Byte(11).ToString(CultureInfo.InvariantCulture) : Color(chunk, 12)),
                            Cell("ShdwForegndTrans", chunk.Byte(15) / 255D), Cell("ShdwPattern", chunk.Byte(21)),
                            Cell("ShapeShdwType", chunk.Byte(22)), Cell("ShapeShdwOffsetX", chunk.Number(24)), Cell("ShapeShdwOffsetY", chunk.Number(33))); break;
                    case 0x87:
                        sheet.Add(new XElement(Ns + "TextBlock", Cell("LeftMargin", chunk.Number(1)), Cell("RightMargin", chunk.Number(10)),
                            Cell("TopMargin", chunk.Number(19)), Cell("BottomMargin", chunk.Number(28)), Cell("VerticalAlign", chunk.Byte(36)),
                            Cell("TextBkgnd", chunk.Byte(37) == 0 ? "0" : Color(chunk, 38)), Cell("TextBkgndTrans", chunk.Byte(41) / 255D), Cell("DefaultTabStop", chunk.Number(43)))); break;
                    case 0x94:
                        sheet.Add(new XElement(Ns + "Char", new XAttribute("IX", characterRuns.Count), Cell("Font", (ushort)(chunk.Byte(4) | chunk.Byte(5) << 8)),
                            Cell("Color", Color(chunk, 7)), Cell("ColorTrans", chunk.Byte(10) / 255D), Cell("Style", chunk.Byte(11) & 7), Cell("Case", chunk.Byte(12)), Cell("Pos", chunk.Byte(13)),
                            Cell("Size", chunk.Number(18))));
                        characterRuns.Add(chunk.U32(0)); break;
                    case 0x95:
                        sheet.Add(new XElement(Ns + "Para", new XAttribute("IX", paragraphs.Count), Cell("IndFirst", chunk.Number(5)), Cell("IndLeft", chunk.Number(14)),
                            Cell("IndRight", chunk.Number(23)), Cell("SpLine", chunk.Number(32)), Cell("SpBefore", chunk.Number(41)), Cell("SpAfter", chunk.Number(50)),
                            Cell("HorzAlign", chunk.Byte(58)), Cell("Bullet", chunk.Byte(59)), Cell("BulletFontSize", chunk.Number(68)), Cell("TextPosAfterBullet", chunk.Number(77))));
                        paragraphs.Add(chunk.U32(0)); break;
                    case 0xa4:
                        sheet.Add(new XElement(Ns + "Misc", Cell("HideText", (chunk.Byte(0) >> 5) & 1))); Unmapped(chunk.Type); break;
                    case 0xbe:
                        sheet.Add(new XElement(Ns + "Group", Cell("SelectMode", chunk.Byte(0)), Cell("DisplayMode", chunk.Byte(1)))); break;
                    case 0x98:
                        sheet.Add(new XElement(Ns + "Foreign", Cell("ImgOffsetX", chunk.Number(1)), Cell("ImgOffsetY", chunk.Number(10)),
                            Cell("ImgWidth", chunk.Number(19)), Cell("ImgHeight", chunk.Number(28))));
                        pictureKind = chunk.Byte(36); break;
                    case 0xc: hasPicture |= AddPicture(sheet, chunk, hasPicture ? 0 : pictureKind); break;
                    case 0x89:
                        geometry ??= NewGeometry();
                        geometry.Add(Cell("NoFill", chunk.Byte(0) & 1), Cell("NoLine", (chunk.Byte(0) >> 1) & 1), Cell("NoShow", (chunk.Byte(0) >> 2) & 1)); break;
                    case 0x8a: case 0x8b: case 0x8c: case 0x8d: case 0x8f: case 0x90: case 0xa5: case 0xa6: case 0xc1: case 0xc3:
                        geometry ??= NewGeometry();
                        if (OutlineRow(chunk, points) is XElement row) {
                            row.SetAttributeValue("IX", ++outlineRows);
                            geometry.Add(row);
                        } else {
                            Unmapped(chunk.Type);
                            if (!hidden) geometry.SetElementValue(Ns + "NoShow", "1");
                            hidden = true;
                        }
                        break;
                    case 0xa1:
                        string field;
                        uint name = chunk.U32(8);
                        if (chunk.Byte(7) == 232 && names.TryGetValue(name, out string? cached)) field = cached;
                        else { field = ""; Unmapped(chunk.Type); }
                        if (fields.ContainsKey(chunk.Id)) throw new InvalidDataException("Binary Visio text field identity is duplicated.");
                        fields.Add(chunk.Id, field); break;
                    case 0xe:
                        if (source != null) throw new InvalidDataException("Binary Visio text record is duplicated.");
                        source = Text(chunk.Text(8)); break;
                    case 0x46: case 0x47: case 0x48: case 0x4a: case 0x4d: case 0x4e:
                    case 0x2d: case 0x68: case 0x65: case 0x66: case 0x69: case 0x6a: case 0x2c: case 0xd: case 0xd1: case 0x83:
                        break; // Header, identity, name and row-list records have no independent visual content.
                    default:
                        Unmapped(chunk.Type); break;
                }
            }
            if (source != null) sheet.Add(ReadText(source, fields, characterRuns, paragraphs));
            if (source?.IndexOf('\ufffc') >= 0) {
                _findings.Add(new OfficeCompatibilityFinding("VSD_CACHED_TEXT_FIELDS", "Text",
                    "Cached string fields are substituted in text; unresolved or numeric fields are omitted and native field recalculation is not retained.",
                    OfficeCompatibilityState.Approximated, OfficeDiagnosticSeverity.Warning,
                    OfficeCompatibilityImpacts.Semantic | OfficeCompatibilityImpacts.Editability, representsLoss: true,
                    sourceLocation: kind + ":" + id));
            }
            return sheet;

            XElement NewGeometry() {
                var added = new XElement(Ns + "Geom", new XAttribute("IX", geometries++));
                sheet.Add(added);
                outlineRows = 0; hidden = false;
                return added;
            }
        }

        internal static string ExpandCachedTextFields(string source, IReadOnlyDictionary<uint, string> fields,
            int remainingCharacters, CancellationToken token, uint index = 0) {
            var output = new StringBuilder();
            for (int position = 0; position < source.Length; position++) {
                if ((position & 0x3ff) == 0) token.ThrowIfCancellationRequested();
                char character = source[position];
                if (character == '\ufffc') {
                    fields.TryGetValue(index++, out string? cached);
                    string addition = cached ?? string.Empty;
                    if (addition.Length > remainingCharacters - output.Length)
                        throw new OfficeLimitExceededException(OfficeLimitOwners.Visio, "MaxTextCharacters", null, message: "Binary Visio text budget exceeded.");
                    output.Append(addition);
                } else {
                    if (output.Length >= remainingCharacters)
                        throw new OfficeLimitExceededException(OfficeLimitOwners.Visio, "MaxTextCharacters", null, message: "Binary Visio text budget exceeded.");
                    output.Append(character);
                }
            }
            return output.ToString();
        }

        private static string Color(VisioBinaryChunks.Chunk chunk, int offset) =>
            "#" + chunk.Byte(offset).ToString("X2", CultureInfo.InvariantCulture) + chunk.Byte(offset + 1).ToString("X2", CultureInfo.InvariantCulture) + chunk.Byte(offset + 2).ToString("X2", CultureInfo.InvariantCulture);

        private XElement ReadColors(VisioBinaryContainer.Node node) {
            var result = new XElement(Ns + "Colors");
            int start = node.Shift;
            VisioBinaryData.Require(node.Data, start, 4);
            int count = node.Data[start + 2];
            VisioBinaryData.Require(node.Data, start + 4, count * 4);
            for (int index = 0; index < count; index++) {
                int offset = start + 4 + index * 4;
                string color = "#" + string.Concat(node.Data.Skip(offset).Take(3).Select(value => value.ToString("X2", CultureInfo.InvariantCulture)));
                result.Add(new XElement(Ns + "ColorEntry", new XAttribute("IX", index), new XAttribute("RGB", color)));
            }
            return result;
        }

        private XElement ReadFonts(VisioBinaryContainer.Node node) {
            var result = new XElement(Ns + "FaceNames");
            foreach (var font in node.Children.Where(child => child.Type == 0xd7)) {
                string name = ReadName(font, 4);
                result.Add(new XElement(Ns + "FaceName", Id(font.Id), new XAttribute("Name", name)));
            }
            return result;
        }

        private XElement ReadStyles(VisioBinaryContainer.Node node) {
            var chunks = Chunks(node);
            var styles = new XElement(Ns + "StyleSheets");
            for (int index = 0; index < chunks.Count; index++) {
                if (chunks[index].Type != 0x4a) continue;
                int end = index + 1;
                while (end < chunks.Count && chunks[end].Type != 0x4a) end++;
                XElement style = ReadSheet(chunks.GetRange(index, end - index), "StyleSheet", chunks[index].Id);
                ApplyStyleReferences(style, chunks[index]); styles.Add(style); index = end - 1;
            }
            return styles;
        }
    }
}
