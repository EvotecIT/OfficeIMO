using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.LegacyXls.Model;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel.LegacyXls.Write {
    /// <summary>
    /// The form controls of a worksheet. Every version of Excel describes them in the worksheet's VML drawing. XLSX files since Excel 2010
    /// repeat the state in a part for each control, which counts more, and the place, name and text in the DrawingML drawing.
    /// </summary>
    internal sealed class LegacyXlsFormControlSource {
        private static readonly XNamespace V = "urn:schemas-microsoft-com:vml", O = "urn:schemas-microsoft-com:office:office", X = "urn:schemas-microsoft-com:office:excel";
        private static readonly string[] OtherControls = { "Dialog", "Edit" };
        private readonly List<Item> _items = new();

        private LegacyXlsFormControlSource() { }

        internal IReadOnlyList<Item> Items => _items;

        /// <summary>Whether the VML drawing holds content other than form controls and notes.</summary>
        internal bool HasOtherContent { get; private set; }

        /// <summary>Whether the VML drawing has controls that only dialog sheets use, or controls inside groups.</summary>
        internal bool HasLostControls { get; private set; }

        /// <summary>Whether the worksheet refers to a control that the VML drawing doesn't show.</summary>
        internal bool HasUnmatchedControls { get; private set; }

        internal static bool IsControl(string? objectType) =>
            LegacyXlsFormControl.TryGetType(objectType, out _) || Array.IndexOf(OtherControls, objectType) >= 0;

        /// <summary>Whether form controls are all that the VML drawings of a worksheet without notes show.</summary>
        internal static bool HoldsOnlyControls(ExcelSheet sheet) {
            LegacyXlsFormControlSource source = Read(sheet);
            return (source._items.Count != 0 || source.HasLostControls) && !source.HasOtherContent && !LegacyXlsHeaderFooterPictureWriter.GetOtherVmlDrawings(sheet).Skip(1).Any();
        }

        internal static LegacyXlsFormControlSource Read(ExcelSheet sheet) {
            var source = new LegacyXlsFormControlSource();
            OfficeXmlNode[] controls = sheet.WorksheetMetadataRoot.Descendants(OfficeXmlNamespaces.SpreadsheetML, "control").ToArray();
            source.HasUnmatchedControls = controls.Length != 0;
            string? id = sheet.WorksheetMetadataRoot.Child(OfficeXmlNamespaces.SpreadsheetML, "legacyDrawing").Attribute(OfficeXmlNamespaces.Relationships, "id");
            ExcelPartRef worksheet = ExcelPartRef.WorksheetForMetadata(sheet), part = string.IsNullOrWhiteSpace(id) ? default : worksheet.GetPartById(id);
            if (part.IsNone || part.Kind != ExcelPartKind.VmlDrawing) return source;
            sheet.CommitCommentVmlChanges();
            XElement? root;
            try {
                using Stream stream = part.OpenRead();
                root = stream.Length == 0 ? null : XDocument.Load(stream, LoadOptions.PreserveWhitespace).Root;
            } catch (XmlException) {
                source.HasOtherContent = true;
                return source;
            }
            if (root == null) return source;

            var parts = new Dictionary<uint, OfficeXmlNode>();
            foreach (OfficeXmlNode control in controls) {
                if (control.UInt32Attribute("shapeId") is uint shapeId && worksheet.GetPartById(control.RelationshipAttribute("id")) is { Kind: ExcelPartKind.ControlProperties } properties) {
                    parts[shapeId] = properties.Root;
                }
            }
            foreach (XElement shape in root.Elements()) {
                if (shape.Name == V + "shapetype" || shape.Name == O + "shapelayout") continue;
                XElement? data = shape.Element(X + "ClientData");
                string? objectType = (string?)data?.Attribute("ObjectType");
                if (shape.Name == V + "shape" && LegacyXlsFormControl.TryGetType(objectType, out ushort type)) {
                    source._items.Add(new Item(shape, data!, type, parts));
                } else if (IsControl(objectType) || shape.Name == V + "group" && shape.Descendants(X + "ClientData").Any(static item => IsControl((string?)item.Attribute("ObjectType")))) {
                    source.HasLostControls = true;
                } else if (!string.Equals(objectType, "Note", StringComparison.OrdinalIgnoreCase)) {
                    source.HasOtherContent = true;
                }
            }
            var shown = new HashSet<string>(source._items.Select(static item => item.ShapeId), StringComparer.OrdinalIgnoreCase);
            source.HasUnmatchedControls = controls.Any(control => !shown.Contains("_x0000_s" + control.Attribute("shapeId")));
            return source;
        }

        /// <summary>One control of the worksheet.</summary>
        internal sealed class Item {
            private readonly XElement _shape, _data;
            private readonly OfficeXmlNode _properties;

            internal Item(XElement shape, XElement data, ushort type, IReadOnlyDictionary<uint, OfficeXmlNode> parts) {
                _shape = shape;
                _data = data;
                string id = (string?)shape.Attribute("id") ?? string.Empty;
                ShapeId = (string?)shape.Attribute(O + "spid") ?? id;
                if (ShapeId != id && id.Length != 0) Name = XmlConvert.DecodeName(id);
                if (ShapeId.StartsWith("_x0000_s", StringComparison.OrdinalIgnoreCase) && uint.TryParse(ShapeId.Substring(8), NumberStyles.None, CultureInfo.InvariantCulture, out uint number)) {
                    parts.TryGetValue(number, out _properties);
                }
                Control = ReadControl(type);
            }

            internal string ShapeId { get; }
            internal string? Name { get; }
            internal LegacyXlsFormControl Control { get; }
            internal string? Description => (string?)_shape.Attribute("alt");
            internal bool IsHidden => ((string?)_shape.Attribute("style") ?? string.Empty).Replace(" ", string.Empty).IndexOf("visibility:hidden", StringComparison.OrdinalIgnoreCase) >= 0;
            internal bool HasMacro => !string.IsNullOrWhiteSpace(Text("FmlaMacro")) || !string.IsNullOrWhiteSpace(_properties.Attribute("fmlaMacro"));

            /// <summary>The text, whose lines are elements of their own or end with a break.</summary>
            internal string Label {
                get {
                    var lines = new List<string> { string.Empty };
                    foreach (XNode node in _shape.Elements(V + "textbox").DescendantNodes()) {
                        if (node is XText text) lines[lines.Count - 1] += text.Value;
                        else if (node is XElement { Name.LocalName: "br" } || node is XElement { Name.LocalName: "div" } line && line.ElementsBeforeSelf().Any()) lines.Add(string.Empty);
                    }
                    return string.Join("\n", lines.Select(Collapse)).TrimEnd('\n');
                }
            }

            // The parts of the text with the elements that format them.
            private IEnumerable<(XElement? Font, bool Bold, bool Italic, bool Underline, bool Strike)> Formats => _shape.Elements(V + "textbox").DescendantNodes().OfType<XText>().Where(static text => !string.IsNullOrWhiteSpace(text.Value))
                .Select(static text => ((XElement?)text.Ancestors("font").FirstOrDefault(), text.Ancestors("b").Any(), text.Ancestors("i").Any(), text.Ancestors("u").Any(), text.Ancestors("s").Concat(text.Ancestors("strike")).Any()));

            /// <summary>Whether parts of the text differ in their font, size, color, or in being bold, italic, underlined or struck through.</summary>
            internal bool HasMixedText => Formats.Select(static part => ((string?)part.Font?.Attribute("face"), (string?)part.Font?.Attribute("size"), (string?)part.Font?.Attribute("color"), part.Bold, part.Italic, part.Underline, part.Strike)).Distinct().Skip(1).Any();

            /// <summary>The settings of the common object data: locked, disabled, printed, and with an automatic fill and line.</summary>
            internal ushort ObjectFlags => (ushort)((Flag("Locked", true) ? 0x0001 : 0) | (Flag("Disabled", false) ? 0x0080 : 0) | (Flag("PrintObject", true) ? 0x0010 : 0)
                | (Flag("AutoFill", true) ? 0x2000 : 0) | (Flag("AutoLine", true) ? 0x4000 : 0));

            internal bool IsTextLocked => Flag("LockText", true);

            internal (int Horizontal, int Vertical) Alignment => (
                Text("TextHAlign") switch { "Center" => 2, "Right" => 3, "Justify" => 4, "Distributed" => 7, _ => 1 },
                Text("TextVAlign") switch { "Center" => 2, "Bottom" => 3, "Justify" => 4, "Distributed" => 7, _ => 1 });

            /// <summary>The first font of the text: its name, size in points, color, and whether it is bold, italic, underlined and struck through.</summary>
            internal (string? Name, double? Size, string? Color, bool Bold, bool Italic, bool Underline, bool Strike) Font {
                get {
                    (XElement? font, bool bold, bool italic, bool underline, bool strike) = Formats.FirstOrDefault();
                    double? size = double.TryParse((string?)font?.Attribute("size"), NumberStyles.Float, CultureInfo.InvariantCulture, out double value) && value is > 0D and < 10000D ? value / 20D : null;
                    return ((string?)font?.Attribute("face"), size, ParseColor((string?)font?.Attribute("color")), bold, italic, underline, strike);
                }
            }

            /// <summary>The color of the fill, or null when the control has none of its own.</summary>
            internal string? FillColor => IsOff("filled") ? null : ParseColor((string?)_shape.Attribute("fillcolor"));

            /// <summary>The color of the outline, or null when the control has none of its own.</summary>
            internal string? LineColor => IsOff("stroked") ? null : ParseColor((string?)_shape.Attribute("strokecolor"));

            /// <summary>The width of the outline in points.</summary>
            internal double LineWidth => (string?)_shape.Attribute("strokeweight") is { } width && width.EndsWith("pt", StringComparison.OrdinalIgnoreCase)
                && double.TryParse(width.Substring(0, width.Length - 2), NumberStyles.Float, CultureInfo.InvariantCulture, out double points) && points is > 0D and < 1584D ? points : 0.75D;

            /// <summary>Whether the fill or outline is more than one color that can be read.</summary>
            internal bool HasOtherPaint => !IsOff("filled") && (_shape.Attribute("fillcolor") != null && FillColor == null || _shape.Elements(V + "fill").Attributes("type").Any(static type => type.Value != "solid"))
                || !IsOff("stroked") && (_shape.Attribute("strokecolor") != null && LineColor == null || _shape.Elements(V + "stroke").Attributes("dashstyle").Any(static style => style.Value != "solid"));

            private bool IsOff(string name) => (string?)_shape.Attribute(name) is { } value && (value.StartsWith("f", StringComparison.OrdinalIgnoreCase) || value == "0");

            // Excel writes the place in its palette after a color, as in "#ff0 [13]".
            private static string? ParseColor(string? value) =>
                value != null && OfficeColor.TryParse(value.Split('[')[0].Trim(), out OfficeColor color) ? $"{color.R:X2}{color.G:X2}{color.B:X2}" : null;

            /// <summary>The cells the control covers, with offsets in pixels, or null when its drawing doesn't say.</summary>
            internal int[]? Anchor {
                get {
                    string[] parts = (Text("Anchor") ?? string.Empty).Split(',');
                    var values = new int[8];
                    for (int index = 0; index < values.Length; index++) {
                        if (parts.Length != values.Length || !int.TryParse(parts[index].Trim(), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out values[index])) return null;
                    }
                    return values;
                }
            }

            /// <summary>How the control follows its cells: 0 when it moves and changes size with them, 2 when it only moves and 3 when it stays.</summary>
            internal int Placement => Flag("MoveWithCells", false) ? 3 : Flag("SizeWithCells", false) ? 2 : 0;

            private LegacyXlsFormControl ReadControl(ushort type) {
                // The part of a control has its whole state, and what it doesn't state has its default.
                string? State(string vml, string property) => _properties.Exists ? _properties.Attribute(property) : Text(vml);
                int Number(string vml, string property, int missing) =>
                    int.TryParse(State(vml, property), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out int value) ? Math.Max(short.MinValue, Math.Min(short.MaxValue, value)) : missing;
                bool Setting(string vml, string property) => _properties.Exists ? _properties.BooleanAttribute(property) == true : Flag(vml, false);
                static string? Formula(string? value) => string.IsNullOrWhiteSpace(value) ? null : value!.Trim().TrimStart('=');

                var control = new LegacyXlsFormControl(type) {
                    Accelerator = int.TryParse(Text("Accel"), NumberStyles.None, CultureInfo.InvariantCulture, out int key) && key <= ushort.MaxValue ? key : 0, // Only the VML drawing has it.
                    LinkedCell = Formula(State("FmlaLink", "fmlaLink")),
                    ListRange = Formula(State("FmlaRange", "fmlaRange")),
                    IsFlat = Setting("NoThreeD", "noThreeD") || Setting("NoThreeD2", "noThreeD2"),
                    IsFirstRadio = Setting("FirstButton", "firstButton"),
                    IsHorizontal = Setting("Horiz", "horiz"),
                    Checked = (_properties.Exists ? _properties.Attribute("checked") : Text("Checked")) switch { "1" or "Checked" => 1, "2" or "Mixed" => 2, _ => 0 },
                    Value = Number("Val", "val", 0),
                    Minimum = Number("Min", "min", 0),
                    Increment = Number("Inc", "inc", 1),
                    Page = Number("Page", "page", 10),
                    BarWidth = Number("Dx", "dx", 22),
                    Selected = Math.Max(0, Number("Sel", "sel", 0)),
                    DropLines = Math.Max(0, Number("DropLines", "dropLines", 8)),
                    DropStyle = State("DropStyle", "dropStyle")?.ToLowerInvariant() switch { "comboedit" => 1, "simple" => 2, _ => 0 },
                    SelectionKind = State("SelType", "seltype")?.ToLowerInvariant() switch { "multi" => 1, "extend" or "extended" => 2, _ => 0 }
                };
                control.Maximum = Number("Max", "max", control.IsBar ? 100 : 0);
                foreach (string entry in (State("MultiSel", "multiSel") ?? string.Empty).Split(',')) {
                    if (int.TryParse(entry.Trim(), NumberStyles.None, CultureInfo.InvariantCulture, out int place)) control.SelectedEntries.Add(place);
                }
                OfficeXmlNode list = _properties.Children().ToList().FirstOrDefault(static child => child.LocalName == "itemLst");
                control.Entries.AddRange(list.Exists ? list.Children().ToList().Select(static item => item.Attribute("val") ?? string.Empty) : _data.Elements(X + "ListItem").Select(static item => item.Value));
                return control;
            }

            private string? Text(string name) => _data.Element(X + name)?.Value.Trim();

            // An empty element switches its setting on.
            private bool Flag(string name, bool missing) => Text(name) is { } value ? !(value.StartsWith("f", StringComparison.OrdinalIgnoreCase) || value == "0") : missing;

            private static string Collapse(string text) => string.Join(" ", text.Split(new[] { ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries));
        }
    }
}
