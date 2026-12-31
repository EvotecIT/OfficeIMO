using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.Excel.LegacyXls.Model;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        /// <summary>The highest number that an imported form control of any worksheet has.</summary>
        internal int LastFormControlShapeId { get; set; }
    }

    public partial class ExcelSheet {
        private const string Drawing2010Namespace = "http://schemas.microsoft.com/office/drawing/2010/main";

        // The number of the control that was added last, so that adding many of them doesn't count the shapes again each time.
        private int _lastFormControlShapeId;
        private OfficeXmlNode _lastFormControlAnchor;
        private ExcelPartRef _formControlVmlPart;

        /// <summary>What a form control has besides its state: its name, how it follows its cells, and the settings of its object.</summary>
        internal sealed record ImportedFormControl(LegacyXlsFormControl Control, string? Name, string? Description, bool IsHidden, bool IsLocked, bool IsPrinted, bool IsDisabled,
            bool HasAutomaticFill, bool HasAutomaticLine, ExcelDrawingPlacement Placement, (int Column, long ColumnOffset, int Row, long RowOffset) From,
            (int Column, long ColumnOffset, int Row, long RowOffset) To, IReadOnlyList<ExcelRichTextRun> Text, int HorizontalAlignment, int VerticalAlignment, bool IsTextLocked);

        /// <summary>
        /// Adds a form control as Excel stores it: a VML shape, a hidden DrawingML shape, and a part with its state that the worksheet refers to.
        /// </summary>
        /// <param name="shape">The DrawingML shape, with its fill, line and text, made in the drawing part's tree.</param>
        /// <param name="source">The control.</param>
        internal OfficeXmlNode AddImportedFormControl(OfficeXmlNode shape, ImportedFormControl source) {
            LegacyXlsFormControl control = source.Control;
            ExcelPartRef vmlPart = _formControlVmlPart.Exists ? _formControlVmlPart : _formControlVmlPart = GetOrCreateCommentVmlPart();
            XDocument document = LoadCommentVmlDocument(vmlPart);
            XElement root = document.Root!;
            ExcelPartRef drawingPart = GetImportedDrawingPart();
            int id = NextFormControlShapeId(root, drawingPart.Root);
            string shapeId = "_x0000_s" + id.ToString(CultureInfo.InvariantCulture);
            string name = string.IsNullOrEmpty(source.Name) ? control.Title + " " + (id % 1024).ToString(CultureInfo.InvariantCulture) : source.Name!;
            root.Add(CreateFormControlVml(source, shape, name, shapeId, id % 1024));
            KeepVmlDocument(vmlPart, document);
            Persistence.CommentVmlShapes = null;

            OfficeXmlNode nonVisual = shape.New(Xdr, "nvSpPr"), names = nonVisual.New(Xdr, "cNvPr"), extensions = names.New(A, "extLst"), extension = extensions.New(A, "ext");
            names.Attr("id", id).Attr("name", name).Attr("descr", string.IsNullOrEmpty(source.Description) ? null : source.Description).Attr("hidden", true);
            OfficeXmlNode compatibility = extension.CreateElement(Drawing2010Namespace, "compatExt", "a14").Attr("spid", shapeId);
            shape.InsertBefore(nonVisual.With(names.With(extensions.With(extension.Attr("uri", "{63B3BB69-23CF-44E3-9099-C40C66FF867C}").With(compatibility))), nonVisual.New(Xdr, "cNvSpPr")), shape.FirstChild);
            shape.Attr("macro", string.Empty).Attr("textlink", string.Empty);
            if (!source.IsTextLocked) shape.SetAttribute("fLocksText", "0");
            shape = AppendImportedDrawing(drawingPart, shape, source.From, source.To, source.Placement);
            OfficeXmlNode anchor = shape.Parent, clientData = anchor.Child(Xdr, "clientData");
            if (!source.IsLocked) clientData.SetBooleanAttribute("fLocksWithSheet", false);
            if (!source.IsPrinted) clientData.SetBooleanAttribute("fPrintsWithSheet", false);
            anchor.Remove();
            shape = AppendChoice(drawingPart.Root, default, "a14", Drawing2010Namespace, hasFallback: true).Append(anchor).Child(Xdr, "sp");
            for (_lastFormControlAnchor = anchor; _lastFormControlAnchor.Parent != drawingPart.Root;) _lastFormControlAnchor = _lastFormControlAnchor.Parent;

            ExcelPartRef worksheet = ExcelPartRef.WorksheetForMetadata(this), state = worksheet.AddNewPart(ExcelPartKind.ControlProperties, "rIdControl" + id.ToString(CultureInfo.InvariantCulture));
            using (Stream stream = state.OpenWrite()) CreateFormControlState(control, source.IsTextLocked).Save(stream);
            AppendFormControlReference(source, name, id, "rIdControl" + id.ToString(CultureInfo.InvariantCulture));
            return shape;
        }

        // Shape numbers come in blocks of 1,024 from 1,024 on, and the drawing lists the blocks it uses. Excel doesn't open a
        // workbook with controls below that. The controls of each worksheet start in a block that no other worksheet with controls uses.
        private int NextFormControlShapeId(XElement root, OfficeXmlNode drawing) {
            XNamespace v = "urn:schemas-microsoft-com:vml", office = "urn:schemas-microsoft-com:office:office";
            int highest = _lastFormControlShapeId != 0 ? _lastFormControlShapeId : root.Descendants(v + "shape").Select(static item => TryGetVmlShapeId(item, out int number) ? number : 0).DefaultIfEmpty().Max();
            if (_lastFormControlShapeId == 0) highest = Math.Max(highest, 1024 * (_excelDocument.LastFormControlShapeId / 1024 + 1));
            // Shapes that were added since the last control took the numbers after it.
            for (OfficeXmlNode anchor = _lastFormControlAnchor.Exists ? _lastFormControlAnchor.NextSibling : drawing.FirstChild; anchor.Exists; anchor = anchor.NextSibling) {
                foreach (OfficeXmlNode names in anchor.Descendants(Xdr, "cNvPr")) highest = (int)Math.Min(int.MaxValue - 1L, Math.Max(highest, names.UInt32Attribute("id") ?? 0U));
            }
            string block = (++highest / 1024).ToString(CultureInfo.InvariantCulture);
            XAttribute? blocks = root.Elements(office + "shapelayout").Elements(office + "idmap").Attributes("data").FirstOrDefault();
            if (blocks != null && !blocks.Value.Split(',').Contains(block)) blocks.Value = root.Elements(v + "shape").Any() ? blocks.Value + "," + block : block;
            if (_lastFormControlShapeId == 0 && !root.Elements(v + "shapetype").Any(static type => (string?)type.Attribute("id") == "_x0000_t201")) {
                root.Add(new XElement(v + "shapetype", new XAttribute("id", "_x0000_t201"), new XAttribute("coordsize", "21600,21600"), new XAttribute(office + "spt", "201"),
                    new XAttribute("path", "m,l,21600r21600,l21600,xe"), new XElement(v + "stroke", new XAttribute("joinstyle", "miter")),
                    new XElement(v + "path", new XAttribute("shadowok", "f"), new XAttribute(office + "extrusionok", "f"), new XAttribute("strokeok", "f"), new XAttribute("fillok", "f"), new XAttribute(office + "connecttype", "rect")),
                    new XElement(office + "lock", new XAttribute(v + "ext", "edit"), new XAttribute("shapetype", "t"))));
            }
            return _excelDocument.LastFormControlShapeId = _lastFormControlShapeId = highest;
        }

        private static XElement CreateFormControlVml(ImportedFormControl source, OfficeXmlNode drawing, string name, string shapeId, int order) {
            XNamespace v = "urn:schemas-microsoft-com:vml", office = "urn:schemas-microsoft-com:office:office", x = "urn:schemas-microsoft-com:office:excel";
            const string WindowText = "windowText [64]", Window = "window [65]", ButtonFace = "buttonFace [67]";
            LegacyXlsFormControl control = source.Control;
            string Number(int value) => value.ToString(CultureInfo.InvariantCulture);
            var shape = new XElement(v + "shape", new XAttribute("id", XmlConvert.EncodeLocalName(name)!), new XAttribute(office + "spid", shapeId), new XAttribute("type", "#_x0000_t201"),
                new XAttribute("style", "position:absolute;z-index:" + Number(order) + (source.IsHidden ? ";visibility:hidden" : string.Empty)),
                string.IsNullOrEmpty(source.Description) ? null : new XAttribute("alt", source.Description!));

            // A check box or option button can have a fill and line of its own. The others have the colors of the system.
            OfficeXmlNode properties = drawing.Child(Xdr, "spPr");
            string? fill = control.IsCheck ? properties.Child(A, "solidFill").Child(A, "srgbClr").Attribute("val") : null;
            string? line = control.IsCheck ? properties.Child(A, "ln").Child(A, "solidFill").Child(A, "srgbClr").Attribute("val") : null;
            bool isWindow = control.Type is LegacyXlsFormControl.GroupBoxType or LegacyXlsFormControl.ListType, isButton = control.Type == LegacyXlsFormControl.ButtonType;
            if (!control.IsBar) {
                if (!isButton && !isWindow && fill == null) shape.SetAttributeValue("filled", "f");
                shape.SetAttributeValue("fillcolor", fill != null ? "#" + fill : isButton ? ButtonFace : isWindow ? Window : WindowText);
                if (control.IsCheck && line == null) shape.SetAttributeValue("stroked", "f");
                if (!isButton) shape.SetAttributeValue("strokecolor", line != null ? "#" + line : control.IsCheck ? Window : WindowText);
                shape.Add(new XElement(v + "fill", new XAttribute("color2", isButton ? ButtonFace : Window)));
            }
            shape.SetAttributeValue(office + "insetmode", "auto");
            if (control.IsCheck) shape.Add(new XElement(v + "path", new XAttribute("shadowok", "t"), new XAttribute("strokeok", "t"), new XAttribute("fillok", "t")));
            shape.Add(new XElement(office + "lock", new XAttribute(v + "ext", "edit"), new XAttribute("rotation", "t"), control.HasText ? null : new XAttribute("text", "t")));
            if (control.HasText) shape.Add(CreateFormControlText(source));

            var data = new XElement(x + "ClientData", new XAttribute("ObjectType", control.VmlName));
            void Add(string item, string? value) => data.Add(new XElement(x + item, value));
            void AddFlag(string item, bool isOn) {
                if (isOn) data.Add(new XElement(x + item));
            }
            long Pixels(long offset) => (long)Math.Round(offset / 9525D);
            // These two say what the control doesn't do.
            AddFlag("MoveWithCells", source.Placement == ExcelDrawingPlacement.FreeFloating);
            AddFlag("SizeWithCells", source.Placement != ExcelDrawingPlacement.MoveAndSize);
            Add("Anchor", string.Join(", ", new[] { source.From.Column, Pixels(source.From.ColumnOffset), source.From.Row, Pixels(source.From.RowOffset),
                source.To.Column, Pixels(source.To.ColumnOffset), source.To.Row, Pixels(source.To.RowOffset) }.Select(static value => value.ToString(CultureInfo.InvariantCulture))));
            if (!source.IsLocked) Add("Locked", "False");
            if (!source.IsPrinted) Add("PrintObject", "False");
            if (source.IsDisabled) Add("Disabled", null);
            if (!source.HasAutomaticFill) Add("AutoFill", "False");
            if (!source.HasAutomaticLine) Add("AutoLine", "False");
            if (control.HasText) {
                if (AlignmentName(source.HorizontalAlignment, "Right") is { } horizontal) Add("TextHAlign", horizontal);
                if (AlignmentName(source.VerticalAlignment, "Bottom") is { } vertical) Add("TextVAlign", vertical);
                if (!source.IsTextLocked) Add("LockText", "False");
            }
            if (control.Accelerator != 0) Add("Accel", Number(control.Accelerator));
            if (control.IsCheck && control.Checked != 0) Add("Checked", Number(control.Checked));
            if (control.LinkedCell != null) Add("FmlaLink", control.LinkedCell);
            if (control.IsBar || control.IsList) {
                Add("Val", Number(control.Value));
                Add("Min", Number(control.Minimum));
                Add("Max", Number(control.Maximum));
                Add("Inc", Number(control.Increment));
                Add("Page", Number(control.Page));
                AddFlag("Horiz", control.IsHorizontal);
                Add("Dx", Number(control.BarWidth));
            }
            if (control.IsList) {
                if (control.ListRange != null) Add("FmlaRange", control.ListRange);
                foreach (string entry in control.Entries) Add("ListItem", OfficeIMO.Core.Internal.OfficeXmlCharacters.Replace(entry));
                Add("Sel", Number(control.Selected));
                AddFlag("NoThreeD2", control.IsFlat);
                Add("SelType", control.SelectionKind switch { 1 => "Multi", 2 => "Extend", _ => "Single" });
                if (control.SelectedEntries.Count != 0) Add("MultiSel", string.Join(", ", control.SelectedEntries.Select(Number)));
                Add("LCT", "Normal");
                if (control.Type == LegacyXlsFormControl.DropType) {
                    Add("DropStyle", control.DropStyle switch { 1 => "ComboEdit", 2 => "Simple", _ => "Combo" });
                    Add("DropLines", Number(control.DropLines));
                }
            } else {
                AddFlag("NoThreeD", control.IsFlat);
            }
            AddFlag("FirstButton", control.IsFirstRadio);
            shape.Add(data);
            return shape;

            static string? AlignmentName(int alignment, string end) => alignment switch { 2 => "Center", 3 => end, 4 => "Justify", 7 => "Distributed", _ => null };
        }

        private static XElement CreateFormControlText(ImportedFormControl source) {
            XNamespace v = "urn:schemas-microsoft-com:vml", office = "urn:schemas-microsoft-com:office:office";
            string alignment = source.HorizontalAlignment switch { 2 => "center", 3 => "right", 4 or 7 => "justify", _ => "left" };
            XElement NewLine() => new("div", new XAttribute("style", "text-align:" + alignment));
            var lines = new List<XElement> { NewLine() };
            foreach (ExcelRichTextRun run in source.Text) {
                string[] parts = (run.Text ?? string.Empty).Split('\n');
                for (int index = 0; index < parts.Length; index++) {
                    if (index != 0) lines.Add(NewLine());
                    if (parts[index].Length == 0) continue;
                    XNode content = new XText(parts[index]);
                    if (run.Strikethrough) content = new XElement("s", content);
                    if (run.Underline) content = new XElement("u", content);
                    if (run.Italic) content = new XElement("i", content);
                    if (run.Bold) content = new XElement("b", content);
                    string? color = run.Color is { } rgb ? "#" + rgb.R.ToString("x2", CultureInfo.InvariantCulture) + rgb.G.ToString("x2", CultureInfo.InvariantCulture) + rgb.B.ToString("x2", CultureInfo.InvariantCulture) : "auto";
                    lines[lines.Count - 1].Add(new XElement("font", run.FontFamily == null ? null : new XAttribute("face", run.FontFamily),
                        run.FontSize is OfficeLength size ? new XAttribute("size", ((int)Math.Round(size.ToPoints() * 20D)).ToString(CultureInfo.InvariantCulture)) : null, new XAttribute("color", color), content));
                }
            }
            return new XElement(v + "textbox", new XAttribute("style", "mso-direction-alt:auto"), new XAttribute(office + "singleclick", "f"), lines);
        }

        private static XDocument CreateFormControlState(LegacyXlsFormControl control, bool isTextLocked) {
            XNamespace main = Spreadsheet2010Namespace;
            var state = new XElement(main + "formControlPr", new XAttribute("objectType", control.Name));
            void Add(string name, object? value) => state.SetAttributeValue(name, value);
            string? On(bool isOn) => isOn ? "1" : null;
            if (control.IsCheck && control.Checked != 0) Add("checked", control.Checked == 1 ? "Checked" : "Mixed");
            if (control.Type == LegacyXlsFormControl.DropType) {
                if (control.DropLines != 8) Add("dropLines", control.DropLines);
                Add("dropStyle", control.DropStyle switch { 1 => "comboedit", 2 => "simple", _ => "combo" });
            }
            Add("firstButton", On(control.IsFirstRadio));
            Add("fmlaLink", control.LinkedCell);
            Add("fmlaRange", control.ListRange);
            Add("lockText", On(control.HasText && control.Type != LegacyXlsFormControl.GroupBoxType && isTextLocked));
            Add("noThreeD", On(control.IsFlat));
            if (control.IsBar || control.IsList) {
                Add("dx", control.BarWidth);
                Add("val", control.Value);
            }
            if (control.IsBar) {
                Add("horiz", On(control.IsHorizontal));
                Add("inc", control.Increment);
                Add("max", control.Maximum);
                Add("min", control.Minimum);
                Add("page", control.Page);
            }
            if (control.IsList) {
                Add("sel", control.Selected);
                if (control.SelectionKind != 0) Add("seltype", control.SelectionKind == 1 ? "multi" : "extended");
                if (control.SelectedEntries.Count != 0) Add("multiSel", string.Join(", ", control.SelectedEntries));
                if (control.Entries.Count != 0) state.Add(new XElement(main + "itemLst", control.Entries.Select(entry =>
                    new XElement(main + "item", new XAttribute("val", OfficeIMO.Core.Internal.OfficeXmlCharacters.Replace(entry))))));
            }
            return new XDocument(new XDeclaration("1.0", "UTF-8", "yes"), state);
        }

        private void AppendFormControlReference(ImportedFormControl source, string name, int shapeId, string relationshipId) {
            const string DrawingNamespace = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
            OfficeXmlNode worksheet = WorksheetMetadataRoot;
            OfficeXmlNode controls = worksheet.Children(OfficeXmlNamespaces.MarkupCompatibility, "AlternateContent").ToList()
                .Select(static wrapper => wrapper.Child(OfficeXmlNamespaces.MarkupCompatibility, "Choice").Child(WorksheetMarkup, "controls")).FirstOrDefault(static item => item.Exists);
            if (controls.IsNone) {
                // The element takes its place in the order of the worksheet, and then goes into a choice for the versions that know it.
                OfficeXmlNode placeholder = InsertWorksheetElement(worksheet, "controls");
                controls = AppendChoice(worksheet, placeholder, "x14", Spreadsheet2010Namespace, hasFallback: false).AppendNew(WorksheetMarkup, "controls");
                placeholder.Remove();
            }
            OfficeXmlNode control = AppendChoice(controls, default, "x14", Spreadsheet2010Namespace, hasFallback: false).AppendNew(WorksheetMarkup, "control").Attr("shapeId", shapeId);
            control.SetAttribute(OfficeXmlNamespaces.Relationships, "id", relationshipId);
            OfficeXmlNode properties = control.Attr("name", name).AppendNew(WorksheetMarkup, "controlPr");
            string? Off(bool isOn) => isOn ? null : "0";
            properties.Attr("locked", Off(source.IsLocked)).Attr("defaultSize", "0").Attr("print", Off(source.IsPrinted)).Attr("disabled", source.IsDisabled ? "1" : null)
                .Attr("autoFill", Off(source.HasAutomaticFill)).Attr("autoLine", Off(source.HasAutomaticLine)).Attr("autoPict", "0").Attr("altText", string.IsNullOrEmpty(source.Description) ? null : source.Description);
            OfficeXmlNode anchor = properties.AppendNew(WorksheetMarkup, "anchor")
                .Attr("moveWithCells", source.Placement == ExcelDrawingPlacement.FreeFloating ? null : "1").Attr("sizeWithCells", source.Placement == ExcelDrawingPlacement.MoveAndSize ? "1" : null);
            AddCorner("from", source.From);
            AddCorner("to", source.To);

            void AddCorner(string corner, (int Column, long ColumnOffset, int Row, long RowOffset) place) {
                OfficeXmlNode node = anchor.AppendNew(WorksheetMarkup, corner);
                foreach ((string part, long value) in new[] { ("col", place.Column), ("colOff", place.ColumnOffset), ("row", place.Row), ("rowOff", place.RowOffset) }) {
                    OfficeXmlNode item = node.CreateElement(DrawingNamespace, part, "xdr");
                    item.SetInnerText(value.ToString(CultureInfo.InvariantCulture));
                    node.Append(item);
                }
            }
        }

        /// <summary>Adds content only for readers that know a namespace, and returns the element to put it in.</summary>
        private static OfficeXmlNode AppendChoice(OfficeXmlNode parent, OfficeXmlNode before, string prefix, string namespaceUri, bool hasFallback) {
            OfficeXmlNode alternate = parent.InsertBefore(parent.CreateElement(MarkupCompatibilityNamespaceUri, "AlternateContent", "mc"), before);
            OfficeXmlNode choice = alternate.Append(alternate.CreateElement(MarkupCompatibilityNamespaceUri, "Choice", "mc"));
            choice.DeclareNamespace(prefix, namespaceUri);
            choice.SetAttribute("Requires", prefix);
            if (hasFallback) alternate.Append(alternate.CreateElement(MarkupCompatibilityNamespaceUri, "Fallback", "mc"));
            return choice;
        }
    }
}
