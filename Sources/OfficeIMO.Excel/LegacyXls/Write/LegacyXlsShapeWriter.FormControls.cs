using OfficeIMO.Drawing.Binary;
using OfficeIMO.Excel.LegacyXls.Model;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;
using ShapeRecordSet = OfficeIMO.Excel.LegacyXls.Write.LegacyXlsPictureWriter.ShapeRecordSet;
using static OfficeIMO.Excel.LegacyXls.Write.LegacyXlsOfficeArt;

namespace OfficeIMO.Excel.LegacyXls.Write {
    // Buttons, check boxes, lists and the other form controls.
    internal sealed partial class LegacyXlsShapeWriter {
        private const ushort HostControl = 201;
        private const long EmusPerPixel = 9525L;
        private readonly LegacyXlsFormControlSource _controls;
        private readonly HashSet<string> _writtenControls = new(StringComparer.OrdinalIgnoreCase);
        // Option buttons refer to the next one of their group, so their objects follow once every control has a number.
        private readonly List<(int Index, LegacyXlsFormControlSource.Item Source, LegacyXlsShapeAnchor Anchor)> _placedControls = new();

        /// <summary>The shape a control has in the DrawingML drawing says which control of the VML drawing it is.</summary>
        internal static string? GetControlId(OfficeXmlNode element) => element.Child(Xdr, "nvSpPr").Child(Xdr, "cNvPr").Child(A, "extLst").Children(A, "ext").ToList()
            .Select(static extension => extension.FirstChild).FirstOrDefault(static content => content.LocalName == "compatExt").Attribute("spid");

        private bool TryWriteControl(OfficeXmlNode element, ExcelPartRef part, Placement placement, LegacyXlsShapeAnchor anchor) {
            if (GetControlId(element) is not { } id) return false;
            if (_controls.Items.FirstOrDefault(item => string.Equals(item.ShapeId, id, StringComparison.OrdinalIgnoreCase)) is not { } source) {
                LegacyXlsPictureWriter.Omit(_sheet, "form controls inside groups, ActiveX controls and controls without a description");
            } else if (_writtenControls.Add(id)) {
                WriteControl(element, part, placement, anchor, source);
            }
            return true;
        }

        /// <summary>Writes the controls that only the VML drawing holds, as Excel 2007 saves them.</summary>
        internal void WriteRemainingControls(ExcelWorksheetGeometryIndex geometry, ExcelPartRef part, Func<bool> hasRoom) {
            foreach (LegacyXlsFormControlSource.Item source in _controls.Items) {
                if (_writtenControls.Contains(source.ShapeId)) continue;
                if (source.Anchor is not { } cells || !LegacyXlsShapeAnchor.TryCreate(cells.Select((value, index) => (index & 1) == 0 ? value : value * EmusPerPixel).ToArray(), source.Placement, geometry, out LegacyXlsShapeAnchor anchor)) {
                    LegacyXlsPictureWriter.Omit(_sheet, "form controls without a place, or that start beyond row 65,536 or column IV");
                    continue;
                }
                if (!hasRoom()) return;
                if (anchor.IsCut) LegacyXlsPictureWriter.ReportCut(_sheet);
                _writtenControls.Add(source.ShapeId);
                WriteControl(CreateShape(source), part, new Placement(BuildOfficeArtRecord(0xf010, instance: 0, version: 0x00, anchor.ToBytes()), IsChild: false, 0L, 0L, 1D, 1D, default), anchor, source);
            }
            if (_controls.HasLostControls) LegacyXlsPictureWriter.Omit(_sheet, "form controls inside groups and controls of dialog sheets");
        }

        // What the DrawingML drawing would say about a control.
        private OfficeXmlNode CreateShape(LegacyXlsFormControlSource.Item source) {
            OfficeXmlNode shape = _sheet.WorksheetMetadataRoot.New(Xdr, "sp"), nonVisual = shape.New(Xdr, "nvSpPr"), names = nonVisual.New(Xdr, "cNvPr");
            names.Attr("name", source.Name).Attr("descr", source.Description);
            shape.Attr("fLocksText", source.IsTextLocked);
            shape.With(nonVisual.With(names));
            if (source.Control.IsCheck) {
                if (source.HasOtherPaint) Approximate("fills and outlines of form controls other than plain ones");
                OfficeXmlNode look = shape.New(Xdr, "spPr"), line = look.New(A, "ln"), paint = look.New(A, "solidFill"), linePaint = line.New(A, "solidFill");
                if (source.FillColor is { } fillColor) look.With(paint.With(paint.NewVal(A, "srgbClr", fillColor)));
                if (source.LineColor is { } lineColor) look.With(line.Attr("w", (int)Math.Round(source.LineWidth * 12700D)).With(linePaint.With(linePaint.NewVal(A, "srgbClr", lineColor))));
                shape.With(look);
            }
            if (source.Control.HasText) {
                if (source.HasMixedText) Approximate("several formats in the text of one form control");
                OfficeXmlNode body = shape.New(Xdr, "txBody"), frame = body.New(A, "bodyPr"), paragraph = body.New(A, "p"), properties = paragraph.New(A, "pPr"), run = paragraph.New(A, "r"), format = run.New(A, "rPr");
                (int horizontal, int vertical) = source.Alignment;
                frame.SetAttribute("anchor", vertical switch { 2 => "ctr", 3 => "b", 4 => "just", 7 => "dist", _ => "t" });
                properties.SetAttribute("algn", horizontal switch { 2 => "ctr", 3 => "r", 4 => "just", 7 => "dist", _ => "l" });
                (string? name, double? size, string? color, bool bold, bool italic, bool underline, bool strike) = source.Font;
                format.Attr("sz", (int)Math.Round((size ?? 8D) * 100D)).Attr("b", bold).Attr("i", italic).Attr("u", underline ? "sng" : null).Attr("strike", strike ? "sngStrike" : null);
                OfficeXmlNode fill = format.New(A, "solidFill");
                format.With(fill.With(fill.NewVal(A, "srgbClr", color ?? "000000")), format.New(A, "latin").Attr("typeface", name ?? "Segoe UI"));
                shape.With(body.With(frame, paragraph.With(properties, run.With(format, run.NewText(A, "t", source.Label)))));
            }
            return shape;
        }

        private void WriteControl(OfficeXmlNode element, ExcelPartRef part, Placement placement, LegacyXlsShapeAnchor anchor, LegacyXlsFormControlSource.Item source) {
            LegacyXlsFormControl control = source.Control;
            OfficeXmlNode names = element.Child(Xdr, "nvSpPr").Child(Xdr, "cNvPr"), properties = element.Child(Xdr, "spPr");
            if (source.HasMacro || !string.IsNullOrEmpty(element.Attribute("macro"))) Approximate("macros assigned to form controls");
            TextRecords? text = control.HasText ? CreateText(element, element.Child(Xdr, "txBody"), isTextBox: true) : null;
            var table = new OfficeArtPropertyTableWriter();
            void Add(params (ushort Id, uint Value)[] values) {
                foreach ((ushort id, uint value) in values) table.Add(id, value);
            }
            // These are the settings that Excel stores for its controls.
            if (control.HasText) Add((0x007f, 0x01000100U), (0x0080, _shapeIdBase + NextObjectId()), (0x0085, 1U), (0x008b, 2U), (0x00bf, 0x001a0008U));
            else Add((0x007f, 0x01040104U), (0x00bf, 0x00080008U));
            if (control.IsCheck) table.Add(0x017f, 0x00290029U);
            bool hasFill = control.IsCheck && FindFill(properties) is { Exists: true, LocalName: not "noFill" };
            bool hasLine = control.IsCheck && properties.Child(A, "ln") is { FirstChild: { Exists: true, LocalName: not "noFill" } };
            bool isWindow = control.Type is LegacyXlsFormControl.GroupBoxType or LegacyXlsFormControl.ListType;
            if (control.Type == LegacyXlsFormControl.ButtonType) Add((0x0181, 0x08000043U), (0x0183, 0x08000043U), (0x01bf, 0x00110011U));
            else if (hasFill) AddFill(table, properties, part, isConnector: false, placement);
            else if (!control.IsBar) Add((0x0181, isWindow ? 0x08000041U : 0x08000040U), (0x0183, 0x08000041U), (0x01bf, isWindow ? 0x00100010U : 0x00100000U));
            if (hasLine) AddLine(table, properties);
            else if (control.IsCheck) Add((0x01c0, 0x08000041U), (0x01cb, 1U), (0x01ff, 0x00080000U));
            else if (!control.IsBar && control.Type != LegacyXlsFormControl.ButtonType) Add((0x01c0, 0x08000040U), (0x01ff, 0x00080008U));
            if (!control.IsBar && control.Type != LegacyXlsFormControl.ButtonType) table.Add(0x023f, 0x00020000U);
            // The DrawingML shape of a control is always hidden, because Excel shows the one of the VML drawing.
            AddNames(table, names, part, source.IsHidden);

            _placedControls.Add((_records.Count, source, anchor));
            _records.Add(new ShapeRecordSet(BuildContainer(placement, HostControl, HasAnchor | HasShapeType, NextObjectId(), table, text != null), Array.Empty<byte>(), text: text));
        }

        /// <summary>Builds the object records of the controls.</summary>
        internal void CompleteControls(LegacyXlsFormulaNameIndex names, int sheetIndex) {
            var next = new Dictionary<int, int>();
            foreach (var group in _placedControls.Where(static item => item.Source.Control.Type == LegacyXlsFormControl.RadioType).GroupBy(FindGroupBox)) {
                var buttons = group.ToList();
                // One button of a group is its first, and has the linked cell.
                var first = buttons.FirstOrDefault(static item => item.Source.Control.IsFirstRadio);
                if (first.Source == null) first = buttons[0];
                for (int index = 0; index < buttons.Count; index++) {
                    buttons[index].Source.Control.IsFirstRadio = buttons[index].Index == first.Index;
                    next[buttons[index].Index] = buttons[(index + 1) % buttons.Count].Index;
                }
            }
            foreach ((int index, LegacyXlsFormControlSource.Item source, _) in _placedControls) {
                byte[] Encode(string? formula) {
                    if (formula == null) return Array.Empty<byte>();
                    if (LegacyXlsFormulaEncoder.TryEncodeListSource(formula, names, sheetIndex, out byte[] tokens, out _)) return tokens;
                    Approximate("cells that a form control uses and that can't be stored, such as cells of other workbooks");
                    return Array.Empty<byte>();
                }
                byte[] record = source.Control.ToRecord((ushort)(index + 1), source.ObjectFlags, Encode(source.Control.LinkedCell), Encode(source.Control.ListRange),
                    (ushort)((next.TryGetValue(index, out int following) ? following : index) + 1), out bool lostEntries);
                if (lostEntries) Approximate("all entries of very long lists in form controls, and entries of more than 255 characters");
                _records[index] = new ShapeRecordSet(_records[index].DrawingPayload, record, text: _records[index].Text);
            }

            // The smallest group box around the middle of a button is its group, and buttons outside of them are one more.
            int FindGroupBox((int Index, LegacyXlsFormControlSource.Item Source, LegacyXlsShapeAnchor Anchor) button) {
                var (left, top, right, bottom) = button.Anchor.Bounds;
                double x = (left + right) / 2D, y = (top + bottom) / 2D;
                return _placedControls.Where(item => item.Source.Control.Type == LegacyXlsFormControl.GroupBoxType && item.Anchor.Bounds is var box
                        && x >= box.Left && x <= box.Right && y >= box.Top && y <= box.Bottom)
                    .OrderBy(static item => (item.Anchor.Bounds.Right - item.Anchor.Bounds.Left) * (item.Anchor.Bounds.Bottom - item.Anchor.Bounds.Top))
                    .Select(static item => item.Index).DefaultIfEmpty(-1).First();
            }
        }
    }
}
