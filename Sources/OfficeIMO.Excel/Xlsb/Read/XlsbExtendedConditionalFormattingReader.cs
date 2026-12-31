using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Projection;
using OfficeIMO.Excel.Xlsb.Styles;
using Ordinary = OfficeIMO.Excel.Xlsb.Write.XlsbWorksheetConditionalFormattingWriter;
using W = OfficeIMO.Excel.Xlsb.Write.XlsbExtendedConditionalFormattingWriter;

namespace OfficeIMO.Excel.Xlsb.Read {
    /// <summary>
    /// Decodes a CONDITIONALFORMATTINGS collection into the Excel 2010 conditional formatting extension of the worksheet. A
    /// collection that can't be decoded stays native as a whole, because its rules share their priorities.
    /// </summary>
    internal sealed class XlsbExtendedConditionalFormattingReader {
        private readonly XlsbWorksheetFeatureReader _owner;
        private List<XlsbRecord>? _records;
        private int _position;

        internal XlsbExtendedConditionalFormattingReader(XlsbWorksheetFeatureReader owner) => _owner = owner;

        internal bool TryRead(XlsbRecord record) {
            if (_records == null) {
                if (record.Type != W.BrtBeginConditionalFormattings) return false;
                _records = new List<XlsbRecord>();
                return true;
            }
            if (record.Type != W.BrtEndConditionalFormattings) {
                _records.Add(record);
                return true;
            }
            try {
                var collections = new List<OfficeXmlNode>();
                for (_position = 0; _position < _records.Count;) collections.Add(ReadCollection());
                if (collections.Count != 0) {
                    OfficeXmlNode group = _owner.ExtensionGroup(ExcelExtensionUris.ConditionalFormatting, W.ElementName);
                    foreach (OfficeXmlNode collection in collections) group.Append(collection);
                }
            } catch (Exception exception) when (exception is InvalidDataException or EndOfStreamException) {
                _owner.Sheet.HasUnprojectedConditionalFormatting = true;
                _owner.Workbook.AddDiagnostic(new XlsbImportDiagnostic("xlsb-conditional-formatting-preserved", OfficeDiagnosticSeverity.Warning,
                    $"Kept the Excel 2010 conditional formatting of worksheet '{_owner.Sheet.Name}' as native records because it could not be decoded: {exception.Message}",
                    _owner.PartName, record.Type, record.Offset));
            }
            _records = null;
            return true;
        }

        internal void Complete() {
            if (_records != null) throw new InvalidDataException($"The XLSB worksheet part '{_owner.PartName}' ends inside its Excel 2010 conditional formatting.");
        }

        private OfficeXmlNode ReadCollection() {
            byte[] payload = Take(W.BrtBeginConditionalFormatting14);
            int offset = 0;
            var (references, _) = XlsbFutureRecord.ReadHeader(payload, ref offset, _owner.PartName);
            if (string.IsNullOrEmpty(references) || payload.Length - offset != 8) throw new InvalidDataException("a collection has no range.");
            OfficeXmlNode collection = _owner.CreateExtension("conditionalFormatting");
            uint rules = BitConverter.ToUInt32(payload, offset);
            if (BitConverter.ToUInt32(payload, offset + 4) != 0) collection.SetBooleanAttribute("pivot", true);
            (int Row, int Column) anchor = Ordinary.FindAnchor(_owner.Sheet.Name, references);
            for (; Peek() == W.BrtBeginCFRule14; rules--) ReadRule(collection, anchor);
            Take(W.BrtEndConditionalFormatting14);
            if (rules != 0) throw new InvalidDataException("a collection has another number of rules than it says.");
            XlsbFutureRecord.AppendText(collection, "sqref", references!);
            return collection;
        }

        private void ReadRule(OfficeXmlNode collection, (int Row, int Column) anchor) {
            byte[] payload = Take(W.BrtBeginCFRule14);
            int offset = 0;
            var (_, formulas) = XlsbFutureRecord.ReadHeader(payload, ref offset, _owner.PartName);
            var cursor = new XlsbBinaryCursor(payload);
            cursor.Skip(offset);
            uint type = cursor.ReadUInt32(), template = cursor.ReadUInt32(), differentialFormat = cursor.ReadUInt32();
            int priority = cursor.ReadInt32();
            uint parameter = cursor.ReadUInt32();
            cursor.Skip(8);
            ushort flags = cursor.ReadUInt16();
            uint[] sizes = { cursor.ReadUInt32(), cursor.ReadUInt32(), cursor.ReadUInt32() };
            cursor.Skip(4);
            var id = new Guid(cursor.ReadBytes(16));
            bool hasId = cursor.ReadUInt32() != 0;
            // Excel leaves the text out of a rule that has none.
            string? text = cursor.Remaining == 0 ? null : XlsbBinaryValueReader.ReadNullableWideString(cursor, 255, _owner.Options);
            bool extends = priority == -1;
            // In a pivot table, Excel leaves the template out of a rule that extends an ordinary data bar.
            if (extends && type == Ordinary.TypeDataBar && template == 0U) template = Ordinary.TemplateDataBar;

            OfficeXmlNode rule = XlsbFutureRecord.Append2010(collection, "cfRule");
            if (!XlsbWorksheetConditionalFormattingReader.Project(rule, type, template, parameter, flags, text, sizes) || sizes[2] != 0
                || sizes.Count(static size => size != 0) != formulas.Count || cursor.Remaining != 0) {
                throw new InvalidDataException("a rule is of an unknown kind.");
            }
            if (extends && (!hasId || type != Ordinary.TypeDataBar) || !extends && priority <= 0) throw new InvalidDataException("a rule has no priority.");
            if (!extends) rule.SetInt32Attribute("priority", priority);
            if ((flags & 0x0002) != 0) rule.SetBooleanAttribute("stopIfTrue", true);
            if (hasId) rule.SetAttribute("id", id.ToString("B").ToUpperInvariant());
            foreach (byte[] formula in formulas) {
                int start = 0;
                XlsbFutureRecord.AppendText(rule, "f", _owner.ReadFormula(formula, ref start, anchor) ?? throw new InvalidDataException("a formula has no text form."));
            }
            switch (type) {
                case Ordinary.TypeGradient: ReadColorScale(rule); break;
                case Ordinary.TypeDataBar: ReadDataBar(rule, extends); break;
                case Ordinary.TypeMultiState: ReadIconSet(rule); break;
                default:
                    if (Peek() == XlsbDifferentialFormatCodec.BrtBeginDXFs) {
                        ReadOwnFormat(rule);
                        break;
                    }
                    if (differentialFormat == W.NoDifferentialFormat) break;
                    // Earlier versions of this library counted in a collection of its own, which Excel doesn't look at.
                    Model.XlsbStylesheet? styles = _owner.Workbook.Stylesheet;
                    bool own = styles?.ExtensionFormats.Count > 0;
                    IReadOnlyList<OfficeXmlNode>? formats = own ? styles!.ExtensionFormats : styles?.DifferentialFormats;
                    if (differentialFormat >= (formats?.Count ?? 0)) throw new InvalidDataException("a rule refers to a missing format.");
                    // The rule shows less than its format holds, so writing it again would lose the rest.
                    if ((own ? styles!.PartialExtensionFormats : styles!.PartialDifferentialFormats).Contains((int)differentialFormat)) _owner.Sheet.HasUnprojectedConditionalFormatting = true;
                    OfficeXmlNode format = XlsbFutureRecord.Append2010(rule, "dxf");
                    foreach (OfficeXmlNode child in formats![(int)differentialFormat].Children()) format.Append(child.Clone());
                    break;
            }
            Take(W.BrtEndCFRule14);
        }

        // Excel stores the format of a rule behind it.
        private void ReadOwnFormat(OfficeXmlNode rule) {
            if (BitConverter.ToUInt32(TakeFields(XlsbDifferentialFormatCodec.BrtBeginDXFs, 4), 0) != 1U) throw new InvalidDataException("a rule has more than one format.");
            byte[] record = Take(XlsbDifferentialFormatCodec.BrtDXF);
            if (record.Length < 4) throw new InvalidDataException("the format of a rule is truncated.");
            Take(XlsbDifferentialFormatCodec.BrtEndDXFs);
            var payload = new byte[record.Length - 4];
            Buffer.BlockCopy(record, 4, payload, 0, payload.Length);
            OfficeXmlNode decoded = rule.CreateElement(OfficeXmlNamespaces.SpreadsheetML, "dxf");
            XlsbDifferentialFormatCodec.Read(decoded, payload, _ => _owner.Sheet.HasUnprojectedConditionalFormatting = true);
            OfficeXmlNode format = XlsbFutureRecord.Append2010(rule, "dxf");
            foreach (OfficeXmlNode child in decoded.Children()) format.Append(child.Clone());
        }

        private void ReadColorScale(OfficeXmlNode rule) {
            Take(W.BrtBeginColorScale14);
            OfficeXmlNode scale = XlsbFutureRecord.Append2010(rule, "colorScale");
            int values = ReadValues(scale);
            if (values is < 2 or > 3) throw new InvalidDataException("a color scale is incomplete.");
            for (int index = 0; index < values; index++) ReadColor(scale, "color");
            Take(W.BrtEndColorScale14);
        }

        private void ReadDataBar(OfficeXmlNode rule, bool extends) {
            byte[] settings = TakeFields(W.BrtBeginDatabar14, 7);
            OfficeXmlNode bar = XlsbFutureRecord.Append2010(rule, "dataBar");
            var fields = new XlsbRecordFields(bar, settings, _owner.Options);
            W.DataBar(fields);
            fields.Complete();
            if (ReadValues(bar) != 2) throw new InvalidDataException("a data bar is incomplete.");
            foreach (string color in W.DataBarColors(settings, extends)) ReadColor(bar, color);
            Take(W.BrtEndDatabar14);
        }

        private void ReadIconSet(OfficeXmlNode rule) {
            byte[] settings = TakeFields(W.BrtBeginIconSet14, 6);
            OfficeXmlNode set = XlsbFutureRecord.Append2010(rule, "iconSet");
            uint code = BitConverter.ToUInt32(settings, 0);
            bool custom = (settings[4] & 1) != 0;
            if (code >= Ordinary.IconSets.Length) throw new InvalidDataException("an icon set is unknown.");
            set.SetAttribute("iconSet", Ordinary.IconSets[code]);
            if ((settings[4] & 2) != 0) set.SetBooleanAttribute("showValue", false);
            if ((settings[4] & 4) != 0) set.SetBooleanAttribute("reverse", true);
            if (custom) set.SetBooleanAttribute("custom", true);
            int values = ReadValues(set);
            if (values != W.IconCount(code)) throw new InvalidDataException("an icon set is incomplete.");
            for (int index = 0; custom && index < values; index++) {
                byte[] icon = TakeFields(W.BrtCFIcon, 8);
                uint source = BitConverter.ToUInt32(icon, 0), number = BitConverter.ToUInt32(icon, 4);
                if (source != W.NoIcons && (source >= Ordinary.IconSets.Length || number >= W.IconCount(source))) throw new InvalidDataException("an icon is unknown.");
                OfficeXmlNode item = XlsbFutureRecord.Append2010(set, "cfIcon");
                item.SetAttribute("iconSet", source == W.NoIcons ? "NoIcons" : Ordinary.IconSets[source]);
                item.SetUInt32Attribute("iconId", source == W.NoIcons ? 0U : number);
            }
            Take(W.BrtEndIconSet14);
        }

        private int ReadValues(OfficeXmlNode visual) {
            int count = 0;
            for (; Peek() == W.BrtCFVO14; count++) {
                byte[] payload = Take(W.BrtCFVO14);
                int offset = 0;
                var (_, formulas) = XlsbFutureRecord.ReadHeader(payload, ref offset, _owner.PartName);
                var cursor = new XlsbBinaryCursor(payload);
                cursor.Skip(offset);
                uint type = cursor.ReadUInt32();
                double number = cursor.ReadDouble();
                cursor.Skip(4); // fSaveGTE
                bool greaterOrEqual = cursor.ReadUInt32() != 0;
                cursor.Skip(4); // cbFmla
                int kind = Array.FindIndex(Ordinary.ValueObjectTypes, item => item.Value == type);
                if (kind < 0 || cursor.Remaining != 0) throw new InvalidDataException("a threshold is of an unknown kind.");
                OfficeXmlNode value = XlsbFutureRecord.Append2010(visual, "cfvo");
                value.SetAttribute("type", Ordinary.ValueObjectTypes[kind].Type);
                if (visual.LocalName == "iconSet" && !greaterOrEqual) value.SetBooleanAttribute("gte", false);
                if (type is not (1 or 4 or 5 or 7)) continue;
                int start = 0;
                XlsbFutureRecord.AppendText(value, "f", formulas.Count == 0 ? InvariantNumberText.GetExact(number)
                    : _owner.ReadFormula(formulas[0], ref start) ?? throw new InvalidDataException("a threshold formula has no text form."));
            }
            return count;
        }

        private void ReadColor(OfficeXmlNode visual, string name) =>
            XlsbStylesheetMarkup.WriteColor(XlsbFutureRecord.Append2010(visual, name), XlsbStylesheetReader.ReadColor(new XlsbBinaryCursor(TakeFields(W.BrtColor14, 8))));

        private int Peek() => _position < _records!.Count ? _records[_position].Type : 0;

        private byte[] Take(int type) {
            if (Peek() != type) throw new InvalidDataException($"record {type} is missing.");
            return _records![_position++].Data;
        }

        // The fields behind a header without ranges or formulas.
        private byte[] TakeFields(int type, int size) {
            byte[] payload = Take(type);
            if (payload.Length != 4 + size) throw new InvalidDataException($"record {type} has another size than expected.");
            var fields = new byte[size];
            Buffer.BlockCopy(payload, 4, fields, 0, size);
            return fields;
        }
    }
}
