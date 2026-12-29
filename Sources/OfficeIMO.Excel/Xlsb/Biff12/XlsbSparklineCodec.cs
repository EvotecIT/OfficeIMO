using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Xlsb.Projection;
using OfficeIMO.Excel.Xlsb.Read;
using OfficeIMO.Excel.Xlsb.Styles;
using OfficeIMO.Excel.Xlsb.Write;

namespace OfficeIMO.Excel.Xlsb.Biff12 {
    /// <summary>Maps the sparkline groups of a worksheet to a SPARKLINEGROUPS collection (MS-XLSB 2.4.156, 2.4.800) and back.</summary>
    internal sealed class XlsbSparklineCodec {
        internal const string ElementName = "sparklineGroups";
        internal const int BrtBeginSparklineGroups = 1058;
        private const int BrtEndSparklineGroups = 1059, BrtBeginSparklineGroup = 1041, BrtEndSparklineGroup = 1042,
            BrtSparkline = 1043, BrtBeginSparklines = 1056, BrtEndSparklines = 1057;
        private static readonly string[] Colors = { "colorSeries", "colorNegative", "colorAxis", "colorMarkers", "colorFirst", "colorLast", "colorHigh", "colorLow" };
        private static readonly string[] Types = { "line", "column", "stacked" };
        private readonly XlsbWorksheetFeatureReader _owner;
        private OfficeXmlNode _group;
        private OfficeXmlNode _sparklines;
        private bool _undecoded;

        internal XlsbSparklineCodec(XlsbWorksheetFeatureReader owner) => _owner = owner;

        #region Writing

        internal static void Append(XlsbWorksheetFeatureRecords records, XlsbWorksheetFeatureContext context) => records.FutureRecords.AddRange(Create(context));

        internal static IReadOnlyList<XlsbGeneratedRecord> Create(XlsbWorksheetFeatureContext context) {
            var result = new List<XlsbGeneratedRecord>();
            foreach (OfficeXmlNode group in XlsbFutureRecord.Groups(XlsbWorksheetMarkup.Child(context.WorksheetMarkup, "extLst"), ElementName).SelectMany(static groups => groups.Children().ToList())) {
                if (!group.Is(XlsbFutureRecord.Excel2010, "sparklineGroup")) throw Refuse(context, group.LocalName);
                WriteGroup(result, group, context);
            }
            if (result.Count == 0) return result;
            result.InsertRange(0, new[] { XlsbFutureRecord.Begin2010, new XlsbGeneratedRecord(BrtBeginSparklineGroups, Array.Empty<byte>()) });
            result.Add(new XlsbGeneratedRecord(BrtEndSparklineGroups, Array.Empty<byte>()));
            result.Add(XlsbFutureRecord.End);
            return result;
        }

        private static void WriteGroup(List<XlsbGeneratedRecord> result, OfficeXmlNode group, XlsbWorksheetFeatureContext context) {
            OfficeXmlNode[] sparklines = XlsbFutureRecord.Children(group, "sparklines").SelectMany(static list => list.Children().ToList()).ToArray();
            // A group shows nothing without sparklines, and the format has no empty one.
            if (sparklines.Length == 0) return;
            foreach (OfficeXmlNode child in group.Children()) {
                bool known = child.NamespaceUri == XlsbFutureRecord.Excel2010 ? child.LocalName == "sparklines" || Array.IndexOf(Colors, child.LocalName) >= 0
                    : child.Is(ExcelSheet.ExcelFormulaNamespace, "f");
                if (!known) throw Refuse(context, child.LocalName);
            }
            using var payload = new MemoryStream();
            XlsbFutureRecord.WriteHeader(payload, formulas: EncodeRange(group, context));
            var fields = new XlsbRecordFields(group);
            Settings(fields);
            byte[] settings = fields.Complete();
            // The colors stand between the flags and the numbers.
            payload.Write(settings, 0, 2);
            foreach (string name in Colors) {
                OfficeXmlNode color = group.Child(XlsbFutureRecord.Excel2010, name);
                // The record has no way to leave a color out or to call it automatic, so a missing one becomes black.
                if (color.IsNone) payload.Write(new byte[] { 0x05, 0, 0, 0, 0, 0, 0, 0xFF }, 0, 8);
                else XlsbStylesheetPartWriter.WriteColor(payload, color);
            }
            payload.Write(settings, 2, settings.Length - 2);
            result.Add(new XlsbGeneratedRecord(BrtBeginSparklineGroup, payload.ToArray()));
            result.Add(new XlsbGeneratedRecord(BrtBeginSparklines, Array.Empty<byte>()));
            foreach (OfficeXmlNode sparkline in sparklines) {
                string? cell = XlsbFutureRecord.ReadText(sparkline, "sqref");
                if (!sparkline.Is(XlsbFutureRecord.Excel2010, "sparkline") || string.IsNullOrWhiteSpace(cell)) throw Refuse(context, sparkline.LocalName);
                using var item = new MemoryStream();
                XlsbFutureRecord.WriteHeader(item, cell, context.Sheet.Name, "sparkline", EncodeRange(sparkline, context));
                result.Add(new XlsbGeneratedRecord(BrtSparkline, item.ToArray()));
            }
            result.Add(new XlsbGeneratedRecord(BrtEndSparklines, Array.Empty<byte>()));
            result.Add(new XlsbGeneratedRecord(BrtEndSparklineGroup, Array.Empty<byte>()));
        }

        private static byte[][] EncodeRange(OfficeXmlNode owner, XlsbWorksheetFeatureContext context) =>
            XlsbFutureRecord.ReadText(owner, "f") is { Length: > 0 } range
                ? new[] { context.EncodeFormula(range, "sparkline", ExcelNativeFormulaOperandTypes.Reference) } : Array.Empty<byte[]>();

        private static NotSupportedException Refuse(XlsbWorksheetFeatureContext context, string name) =>
            new($"Native XLSB generation cannot encode '{name}' in the sparklines of worksheet '{context.Sheet.Name}'.");

        #endregion

        // The record without its header and colors.
        private static void Settings(XlsbRecordFields fields) {
            fields.Flag("dateAxis", false);
            fields.BitChoice("displayEmptyCellsAs", 2, ("zero", 0U), ("gap", 1U), ("span", 2U));
            fields.Flag("markers", false);
            fields.Flag("high", false);
            fields.Flag("low", false);
            fields.Flag("first", false);
            fields.Flag("last", false);
            fields.Flag("negative", false);
            fields.Flag("displayXAxis", false);
            fields.Flag("displayHidden", false);
            // One bit each for an own axis end per sparkline and for a shared one; neither means a fixed end.
            uint ends = fields.Reading ? fields.ReadBits(4) : AxisEnd(fields, "maxAxisType") | AxisEnd(fields, "minAxisType") << 1;
            if (!fields.Reading) fields.WriteBits(ends, 4);
            fields.Flag("rightToLeft", false);
            foreach ((string type, string value, int shift) in new[] { ("maxAxisType", "manualMax", 0), ("minAxisType", "manualMin", 1) }) {
                uint end = ends >> shift & 5U;
                if (fields.Reading) {
                    double number = fields.ReadDouble();
                    if (end == 5U) throw new InvalidDataException("A sparkline group has a contradictory axis.");
                    if (end == 4U) fields.Element.SetAttribute(type, "group");
                    if (end != 0U) continue;
                    fields.Element.SetAttribute(type, "custom");
                    fields.Element.SetAttribute(value, InvariantNumberText.Get(number));
                } else {
                    fields.WriteDouble(end == 0U ? fields.ParseDouble(value) ?? 0D : 0D);
                    fields.Ignore(value);
                }
            }
            fields.Double("lineWeight", 0.75D);
            fields.Choice("type", 4, Types, "line");
        }

        private static uint AxisEnd(XlsbRecordFields fields, string name) => fields.Attribute(name) switch {
            null or "individual" => 1U,
            "group" => 4U,
            "custom" => 0U,
            _ => throw fields.Unsupported(name)
        };

        #region Reading

        internal bool TryRead(XlsbRecord record) {
            if (record.Type is not (>= BrtBeginSparklineGroup and <= BrtSparkline) and not (>= BrtBeginSparklines and <= BrtEndSparklineGroups)) return false;
            if (_undecoded) return true;
            try {
                switch (record.Type) {
                    case BrtBeginSparklineGroup:
                        if (_group.Exists) throw new InvalidDataException("a group stands inside another one.");
                        ReadGroup(record.Data);
                        break;
                    case BrtBeginSparklines:
                        _sparklines = XlsbFutureRecord.Append2010(_group, "sparklines");
                        break;
                    case BrtSparkline:
                        int offset = 0;
                        var (cell, formulas) = XlsbFutureRecord.ReadHeader(record.Data, ref offset, _owner.PartName);
                        if (cell == null || _sparklines.IsNone || offset != record.Data.Length) throw new InvalidDataException("a sparkline is incomplete.");
                        OfficeXmlNode sparkline = XlsbFutureRecord.Append2010(_sparklines, "sparkline");
                        ReadRange(sparkline, formulas);
                        XlsbFutureRecord.AppendText(sparkline, "sqref", cell);
                        break;
                    case BrtEndSparklineGroup:
                        _owner.ExtensionGroup(ExcelExtensionUris.Sparklines, ElementName).Append(_group);
                        _group = _sparklines = default;
                        break;
                }
            } catch (Exception exception) when (exception is InvalidDataException or EndOfStreamException) {
                _undecoded = true;
                _group = _sparklines = default;
                _owner.Sheet.HasUnprojectedSparklines = true;
                _owner.Workbook.AddDiagnostic(new XlsbImportDiagnostic("xlsb-sparkline-preserved", OfficeDiagnosticSeverity.Warning,
                    $"Kept sparklines of worksheet '{_owner.Sheet.Name}' as native records because they could not be decoded: {exception.Message}", _owner.PartName, record.Type, record.Offset));
            }
            return true;
        }

        private void ReadGroup(byte[] payload) {
            int offset = 0;
            var (_, formulas) = XlsbFutureRecord.ReadHeader(payload, ref offset, _owner.PartName);
            int colors = Colors.Length * 8;
            if (payload.Length - offset < 2 + colors) throw new InvalidDataException("a group is truncated.");
            var settings = new byte[payload.Length - offset - colors];
            Buffer.BlockCopy(payload, offset, settings, 0, 2);
            Buffer.BlockCopy(payload, offset + 2 + colors, settings, 2, settings.Length - 2);
            _group = _owner.CreateExtension("sparklineGroup");
            var fields = new XlsbRecordFields(_group, settings, _owner.Options);
            Settings(fields);
            fields.Complete();
            for (int index = 0; index < Colors.Length; index++) {
                var color = new byte[8];
                Buffer.BlockCopy(payload, offset + 2 + index * 8, color, 0, 8);
                XlsbStylesheetMarkup.WriteColor(XlsbFutureRecord.Append2010(_group, Colors[index]), XlsbStylesheetReader.ReadColor(new XlsbBinaryCursor(color)));
            }
            ReadRange(_group, formulas);
        }

        private void ReadRange(OfficeXmlNode owner, IReadOnlyList<byte[]> formulas) {
            if (formulas.Count == 0) return;
            int offset = 0;
            string? text = formulas.Count == 1 ? _owner.ReadFormula(formulas[0], ref offset) : null;
            XlsbFutureRecord.AppendText(owner, "f", text ?? throw new InvalidDataException("a data range has no text form."));
        }

        internal void Complete() {
            if (_group.Exists) throw new InvalidDataException($"The worksheet part '{_owner.PartName}' ends inside a sparkline group.");
        }

        #endregion
    }
}
