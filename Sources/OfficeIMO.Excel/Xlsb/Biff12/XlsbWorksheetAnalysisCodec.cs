using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Projection;
using OfficeIMO.Excel.Xlsb.Read;
using OfficeIMO.Excel.Xlsb.Write;

namespace OfficeIMO.Excel.Xlsb.Biff12;

/// <summary>
/// The scenarios, watched cells and consolidation of a worksheet: SCENMAN and CELLWATCHES (MS-XLSB 2.1.7.62), and the data
/// consolidation that starts with BrtBeginDCon (2.4.48).
/// </summary>
internal sealed class XlsbWorksheetAnalysisCodec {
    internal const string Scenarios = "scenarios", Consolidation = "dataConsolidate", CellWatches = "cellWatches";
    private const int BrtBeginSct = 502, BrtEndSct = 503, BrtSlc = 504, BrtBeginDRefs = 497, BrtEndDRefs = 498, BrtCellWatch = 607;
    internal const int BrtDRef = 499;
    private const ushort NoScenario = 0xFFFF;
    private const uint NoResultCells = 0xFFFFFFFFU;
    private const int MaximumScenarios = 32_767, MaximumCells = 32, MaximumTextLength = 255, MaximumUserLength = 54;
    private const string BuiltInPrefix = "_xlnm.";

    private static readonly string[] Functions = { "average", "countNums", "count", "max", "min", "product", "stdDev", "stdDevp", "sum", "var", "varp" };

    /// <summary>Each collection by its element, with the records around it, the code of its loss and what to call it.</summary>
    internal static readonly (string Element, int Begin, int End, string LossCode, string Description)[] Collections = {
        (Scenarios, 500, 501, XlsbWriteLoss.Codes.Scenario, "scenarios"),
        (Consolidation, 495, 496, XlsbWriteLoss.Codes.DataConsolidation, "a consolidation"),
        (CellWatches, 605, 606, XlsbWriteLoss.Codes.CellWatch, "watched cells")
    };

    private readonly XlsbWorksheetFeatureReader _owner;
    private readonly List<XlsbRecord> _records = new();
    private int _open = -1;

    internal XlsbWorksheetAnalysisCodec(XlsbWorksheetFeatureReader owner) => _owner = owner;

    /// <summary>Collects the records of one collection and decodes them together. A collection that can't be read stays native.</summary>
    internal bool TryRead(XlsbRecord record) {
        if (_open < 0) {
            _open = Array.FindIndex(Collections, item => item.Begin == record.Type);
            if (_open < 0) return false;
        }
        _records.Add(record);
        var (element, begin, end, _, _) = Collections[_open];
        if (record.Type != end) return true;
        XlsbSheet sheet = _owner.Sheet;
        OfficeXmlNode content = _owner.CreateFeature(element);
        try {
            if (sheet.FeatureElements.Any(item => item.Is(OfficeXmlNamespaces.SpreadsheetML, element))) throw new InvalidDataException($"The worksheet has more than one '{element}' collection.");
            Describe(new XlsbRecordTree(_records, _owner.Options), content, begin, end);
            sheet.AddFeatureElement(content);
        } catch (Exception exception) when (exception is InvalidDataException or EndOfStreamException) {
            sheet.UnreadAnalysis.Add(element);
            if (_owner.Options.ReportPreservedRecords) {
                foreach (XlsbRecord kept in _records) _owner.Workbook.AddPreservedRecord(new XlsbPreservedRecordInfo(_owner.PartName, kept.Type, kept.Offset, kept.Size));
            }
        }
        _records.Clear();
        _open = -1;
        return true;
    }

    internal void Complete() {
        if (_open >= 0) throw new InvalidDataException($"The XLSB worksheet part '{_owner.PartName}' ends inside its '{Collections[_open].Element}' collection.");
    }

    /// <summary>The records of one collection, or none when the worksheet lacks it.</summary>
    internal static IReadOnlyList<XlsbGeneratedRecord> CreateRecords(OfficeXmlNode worksheet, string element) {
        OfficeXmlNode content = XlsbWorksheetMarkup.Child(worksheet, element);
        if (content.IsNone) return Array.Empty<XlsbGeneratedRecord>();
        var (_, begin, end, _, _) = Array.Find(Collections, item => item.Element == element);
        var tree = new XlsbRecordTree();
        Describe(tree, content, begin, end);
        return tree.Output;
    }

    private static void Describe(XlsbRecordTree tree, OfficeXmlNode content, int begin, int end) {
        switch (content.LocalName) {
            case Scenarios:
                tree.Root(content, begin, end, ScenarioManager, node => tree.Each(node, "scenario", BrtBeginSct, BrtEndSct, Scenario, scenario => {
                    tree.Each(scenario, "inputCells", BrtSlc, 0, ScenarioCell);
                    if (tree.Reading) scenario.SetUInt32Attribute("count", (uint)scenario.Children().Count);
                }));
                break;
            case CellWatches:
                tree.Root(content, begin, end, static _ => { }, node => tree.Each(node, "cellWatch", BrtCellWatch, 0, static fields => Cell(fields, "r")));
                break;
            default:
                tree.Root(content, begin, end, ConsolidationSettings, node => tree.Collection(node, "dataRefs", "dataRef", BrtBeginDRefs, BrtEndDRefs,
                    sources => tree.Each(sources, "dataRef", BrtDRef, 0, ConsolidationSource)));
                break;
        }
        if (content.FirstChild.IsNone && content.LocalName != Consolidation) {
            string message = $"The '{content.LocalName}' collection is empty.";
            throw tree.Reading ? new InvalidDataException(message) : new NotSupportedException(message);
        }
    }

    private static void ScenarioManager(XlsbRecordFields fields) {
        int count = fields.Element.Children().Count;
        if (!fields.Reading && count > MaximumScenarios) throw new NotSupportedException($"An XLSB worksheet can have {MaximumScenarios} scenarios.");
        foreach (string name in new[] { "current", "show" }) {
            if (fields.Reading) {
                uint index = fields.ReadUnsigned(2);
                if (index != NoScenario) fields.Element.SetUInt32Attribute(name, index);
            } else {
                uint index = fields.Attribute(name) == null ? NoScenario : XlsbWorkbookMarkup.ReadUInt32(fields.Element, name)!.Value;
                if (index != NoScenario && index >= count) throw fields.Unsupported(name);
                fields.WriteUnsigned(index, 2);
            }
        }
        if (fields.Reading) {
            uint ranges = fields.ReadUnsigned(4);
            if (ranges is 0U or NoResultCells) return;
            if (ranges > MaximumCells) throw new InvalidDataException("The scenarios have too many result cells.");
            byte[] payload = BitConverter.GetBytes(ranges).Concat(fields.ReadBytes(ranges * 16U)).ToArray();
            int offset = 0;
            fields.Element.SetAttribute("sqref", XlsbWorksheetFeatureReader.ReadSqRfX(payload, ref offset, "scenarios"));
        } else if (string.IsNullOrWhiteSpace(fields.Attribute("sqref"))) {
            fields.WriteUnsigned(NoResultCells, 4);
        } else {
            using var payload = new MemoryStream();
            long cells = 0;
            foreach (string part in fields.Attribute("sqref")!.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)) {
                if (!XlsbPayloadWriter.TryParseRange(part, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)) throw fields.Unsupported("sqref");
                cells += (lastRow - firstRow + 1L) * (lastColumn - firstColumn + 1L);
                XlsbPayloadWriter.WriteRfX(payload, firstRow, firstColumn, lastRow, lastColumn);
            }
            if (cells > MaximumCells) throw new NotSupportedException($"The scenarios of a worksheet in an XLSB file can have {MaximumCells} result cells, and these have {cells}.");
            fields.WriteUnsigned((uint)(payload.Length / 16), 4);
            fields.WriteBytes(payload.ToArray());
        }
    }

    private static void Scenario(XlsbRecordFields fields) {
        fields.Ignore("count");
        if (fields.Reading) {
            fields.ReadUnsigned(2);
        } else {
            int cells = fields.Element.Children().Count;
            if (cells is 0 or > MaximumCells) throw new NotSupportedException($"A scenario in an XLSB file has 1 to {MaximumCells} changing cells; '{fields.Attribute("name")}' has {cells}.");
            fields.WriteUnsigned((uint)cells, 2);
        }
        foreach (string name in new[] { "locked", "hidden" }) {
            if (!fields.Reading) fields.WriteUnsigned(fields.ReadBoolean(name) == true ? 1U : 0U, 4);
            else if (fields.ReadUnsigned(4) != 0U) fields.Element.SetBooleanAttribute(name, true);
        }
        ShortText(fields, "name");
        fields.RequiredText("name");
        ShortText(fields, "comment");
        fields.OptionalText("comment");
        ShortText(fields, "user", MaximumUserLength);
        if (fields.Reading) {
            string user = fields.ReadText();
            if (user.Length != 0) fields.SetText("user", user);
        } else {
            fields.WriteText(fields.Attribute("user") is string user ? Utilities.ExcelSanitizer.DecodeXString(user) : string.Empty);
        }
    }

    private static void ScenarioCell(XlsbRecordFields fields) {
        Cell(fields, "r");
        // The record has no place for the state of a cell that was deleted.
        if (!fields.Reading) {
            if (fields.ReadBoolean("deleted") == true) throw fields.Unsupported("deleted");
            if (fields.ReadBoolean("undone") == true) throw fields.Unsupported("undone");
        }
        fields.Padding(4);
        fields.Padding(4);
        fields.Number("numFmtId", 2, 0);
        ShortText(fields, "val");
        fields.RequiredText("val");
    }

    private static void ConsolidationSettings(XlsbRecordFields fields) {
        fields.Choice("function", 1, Functions, "sum");
        if (fields.Reading) {
            fields.Flag("leftLabels", false);
        } else {
            // The two names of the same setting.
            fields.WriteBits(fields.ReadBoolean("leftLabels") == true | fields.ReadBoolean("startLabels") == true ? 1U : 0U, 1);
        }
        fields.Flag("topLabels", false);
        fields.Flag("link", false);
        fields.Unused(5);
    }

    private static void ConsolidationSource(XlsbRecordFields fields) {
        if (fields.Reading) {
            bool isName = fields.ReadUnsigned(1) != 0U, isBuiltIn = fields.ReadUnsigned(1) != 0U;
            if (isName) fields.ReadBytes(16);
            else fields.Range("ref");
            string name = fields.ReadText(), sheet = fields.ReadText();
            if (isName) fields.SetText("name", isBuiltIn ? BuiltInPrefix + name : name);
            if (sheet.Length != 0) fields.SetText("sheet", sheet);
            fields.OptionalText("r:id");
            // Sources in other workbooks stay native, together with the parts that name those workbooks.
            if (!string.IsNullOrEmpty(fields.Attribute("r:id"))) throw new InvalidDataException("A consolidation has a source in another workbook.");
            fields.Element.SetAttribute(OfficeXmlNamespaces.Relationships, "id", null);
            return;
        }
        if (!string.IsNullOrEmpty(fields.Attribute("r:id"))) throw new NotSupportedException("Native XLSB generation cannot encode a consolidation with a source in another workbook.");
        string? text = fields.Attribute("name"), worksheet = fields.Attribute("sheet");
        if (text == null) {
            if (string.IsNullOrEmpty(worksheet)) throw new NotSupportedException("Native XLSB generation requires the worksheet of a consolidated range.");
            fields.WriteUnsigned(0U, 2);
            fields.Range("ref");
            fields.WriteText(string.Empty);
        } else {
            if (fields.Attribute("ref") != null) throw fields.Unsupported("ref");
            string name = Utilities.ExcelSanitizer.DecodeXString(text);
            bool isBuiltIn = name.StartsWith(BuiltInPrefix, StringComparison.OrdinalIgnoreCase);
            fields.WriteUnsigned(1U, 1);
            fields.WriteUnsigned(isBuiltIn ? 1U : 0U, 1);
            foreach (uint reserved in new[] { 1_048_576U, 1_048_576U, 16_384U, 16_384U }) fields.WriteUnsigned(reserved, 4);
            fields.WriteText(isBuiltIn ? name.Substring(BuiltInPrefix.Length) : name);
        }
        fields.WriteText(worksheet == null ? string.Empty : Utilities.ExcelSanitizer.DecodeXString(worksheet));
        fields.WriteText(string.Empty);
    }

    /// <summary>A row and a column that stand for one cell.</summary>
    private static void Cell(XlsbRecordFields fields, string name) {
        if (fields.Reading) {
            uint row = fields.ReadUnsigned(4), column = fields.ReadUnsigned(4);
            if (row >= ExcelA1.MaxRows || column >= ExcelA1.MaxColumns) throw new InvalidDataException($"The {fields.Element.LocalName} record names a cell outside the worksheet.");
            fields.Element.SetAttribute(name, ExcelA1.CellReference((int)row + 1, (int)column + 1));
            return;
        }
        if (!XlsbPayloadWriter.TryParseRange(fields.Attribute(name) ?? string.Empty, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)
            || firstRow != lastRow || firstColumn != lastColumn) throw fields.Unsupported(name);
        fields.WriteUnsigned((uint)firstRow - 1U, 4);
        fields.WriteUnsigned((uint)firstColumn - 1U, 4);
    }

    private static void ShortText(XlsbRecordFields fields, string name, int maximum = MaximumTextLength) {
        if (!fields.Reading && fields.Attribute(name) is string text && Utilities.ExcelSanitizer.DecodeXString(text).Length > maximum)
            throw new NotSupportedException($"The '{name}' of a scenario can have {maximum} characters in an XLSB file.");
    }
}
