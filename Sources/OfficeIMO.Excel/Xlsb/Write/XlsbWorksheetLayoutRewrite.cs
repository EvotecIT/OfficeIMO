using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Projection;

namespace OfficeIMO.Excel.Xlsb.Write;

/// <summary>
/// The edits to the layout, properties, protection, print settings and filter of a loaded worksheet. Each setting that did
/// not change keeps its native records; a changed one is encoded with the writers that new workbooks use.
/// </summary>
internal sealed class XlsbWorksheetLayoutRewrite {
    private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
    private const int BrtFRTBegin = 35, BrtFRTEnd = 36, BrtBeginWsViews = 133, BrtEndWsViews = 134, BrtBeginWsView = 137, BrtEndWsView = 138,
        BrtWsProp = 147, BrtBeginMergeCells = 177, BrtEndMergeCells = 178, BrtBeginColInfos = 390, BrtEndColInfos = 391, BrtPageSetup = 478,
        BrtWsFmtInfo = 485, BrtSheetProtection = 535, BrtSheetProtectionIso = 678;

    // Records that name cells by position and that the document model doesn't show, so moving cells would leave them behind.
    private static readonly Dictionary<int, string> PositionRecords = new() {
        [XlsbDynamicArrayMetadata.BrtValueMeta] = "pictures or linked data in cells", [422] = "custom views", [495] = "a consolidation",
        [500] = "scenarios", [536] = "protected ranges", [594] = "smart tags", [605] = "watched cells", [638] = "embedded objects", [643] = "form controls",
        [680] = "protected ranges", [1103] = "protected ranges", [1104] = "protected ranges", [1105] = "ignored errors", [2070] = "add-in content"
    };

    // Page setup values and their places in BrtPageSetup.
    private static readonly (string Name, int Offset)[] PageSetupValues = {
        ("paperSize", 0), ("scale", 4), ("horizontalDpi", 8), ("verticalDpi", 12), ("copies", 16), ("firstPageNumber", 20)
    };

    private readonly ExcelSheet _sheet;
    private readonly XlsbSheet _source;
    private readonly OfficeXmlNode _worksheet;
    private readonly int _cellFormatCount;
    private readonly Lazy<IReadOnlyList<XlsbRecord>> _records;
    private readonly List<XlsbRecordBlockEdit> _edits = new();

    private XlsbWorksheetLayoutRewrite(ExcelSheet sheet, XlsbSheet source, byte[] part, int cellFormatCount) {
        _sheet = sheet;
        _source = source;
        _worksheet = XlsbWorksheetMarkup.Root(sheet);
        _cellFormatCount = cellFormatCount;
        _records = new Lazy<IReadOnlyList<XlsbRecord>>(() => {
            using var input = new MemoryStream(part, writable: false);
            return XlsbRecordReader.ReadAll(input);
        });
    }

    internal IReadOnlyList<XlsbRecordBlockEdit> Edits => _edits;

    /// <summary>The new row settings by zero-based row, for the rows whose settings changed.</summary>
    internal IReadOnlyDictionary<int, byte[]> RowProperties { get; private set; } = new Dictionary<int, byte[]>();

    /// <summary>The zero-based rows of the source that the worksheet no longer has.</summary>
    internal ISet<int> RemovedRows { get; private set; } = new HashSet<int>();

    /// <param name="document">The workbook being saved.</param>
    /// <param name="sheet">The edited worksheet.</param>
    /// <param name="source">The worksheet as it was loaded.</param>
    /// <param name="textRuns">Reads the text of the edited cells.</param>
    /// <param name="part">The worksheet part as it was loaded.</param>
    /// <param name="cellFormatCount">The number of cell formats in the saved workbook.</param>
    internal static XlsbWorksheetLayoutRewrite Create(ExcelDocument document, ExcelSheet sheet, XlsbSheet source, XlsbCellTextRuns textRuns,
        byte[] part, int cellFormatCount) {
        var rewrite = new XlsbWorksheetLayoutRewrite(sheet, source, part, cellFormatCount);
        rewrite.CheckMovedCells(document, textRuns);
        rewrite.AddLayout();
        rewrite.AddProperties();
        rewrite.AddProtection();
        rewrite.AddPrintSettings();
        if (XlsbWorksheetAutoFilterPlan.IsChanged(sheet, source))
            rewrite.Edit(XlsbWriteLoss.Codes.AutoFilter, () => new[] { XlsbWorksheetAutoFilterPlan.CreateEdit(sheet, source) });
        return rewrite;
    }

    // A setting the save leaves out keeps its source records.
    private void Edit(string code, Func<XlsbRecordBlockEdit[]> create) {
        XlsbRecordBlockEdit[] created = Array.Empty<XlsbRecordBlockEdit>();
        if (XlsbWriteLoss.TryWrite(code, _sheet, () => created = create())) _edits.AddRange(created);
    }

    private void CheckMovedCells(ExcelDocument document, XlsbCellTextRuns textRuns) {
        if (!document.HasMovedXlsbCells(sheet: null)) return;
        var kept = new List<string>();
        // The text of these formulas is unknown, so their references can't follow the cells of any worksheet.
        bool unreadable = document.HasMovedXlsbCells(_sheet) ? document.HasMovedUnreadableXlsbFormulas(_sheet)
            : XlsbWorksheetCellExtractor.FindKeptUnreadFormulas(document, _sheet, _source, textRuns).Count != 0;
        if (unreadable) kept.Add("formulas that could not be read");
        if (document.HasMovedXlsbCells(_sheet)) {
            kept.AddRange(_records.Value.Select(static record => PositionRecords.TryGetValue(record.Type, out string? name) ? name : null).OfType<string>().Distinct());
            if (_source.HasUnprojectedConditionalFormatting) kept.Add("conditional formatting");
            if (_source.HasUndecodedDataValidations || _source.HasExtendedDataValidations) kept.Add("data validations");
            if (_source.HasUnprojectedSparklines) kept.Add("sparklines");
            if (_source.HasUnreadableTables) kept.Add("tables that could not be read");
        }
        if (kept.Count == 0) return;
        XlsbWriteLoss.OmitOrRefuse(XlsbWriteLoss.Codes.Layout, _sheet,
            $"Native XLSB rewriting cannot move cells while worksheet '{_sheet.Name}' holds {string.Join(", ", kept)} kept as native records, which would refer to the wrong cells.");
    }

    private void AddLayout() {
        OfficeXmlNode loaded = XlsbWorksheetGeometryProjector.CreateLoaded(_source);
        if (!XlsbWorksheetGeometryProjector.MatchesViews(_worksheet, loaded))
            Edit(XlsbWriteLoss.Codes.Layout, () => new[] { new XlsbRecordBlockEdit(BrtBeginWsViews, BrtEndWsViews, CreateViews()) });
        bool Changed(string name) => !XlsbWorksheetMarkup.MatchesChild(_worksheet, name, loaded.Child(Spreadsheet, name));
        double defaultHeight = _source.FormatInfo?.DefaultRowHeight ?? 15D;
        double newHeight = defaultHeight;
        if (Changed("sheetFormatPr")) {
            Edit(XlsbWriteLoss.Codes.Layout, () => {
                var records = new List<XlsbGeneratedRecord>();
                OfficeXmlNode format = Single("sheetFormatPr");
                XlsbWorksheetGeometryPlan.AppendFormatRecord(records, format, _sheet.Name);
                newHeight = format.Attribute("defaultRowHeight") is string height ? System.Xml.XmlConvert.ToDouble(height) : 15D;
                return new[] { new XlsbRecordBlockEdit(BrtWsFmtInfo, BrtWsFmtInfo, records) };
            });
        }
        if (Changed("cols")) {
            Edit(XlsbWriteLoss.Codes.Layout, () => {
                var records = new List<XlsbGeneratedRecord>();
                XlsbWorksheetGeometryPlan.AppendColumnRecords(records, Single("cols"), _cellFormatCount, _sheet.Name);
                return new[] { new XlsbRecordBlockEdit(BrtBeginColInfos, BrtEndColInfos, records) };
            });
        }
        if (Changed("mergeCells")) {
            Edit(XlsbWriteLoss.Codes.Layout, () => {
                Single("mergeCells");
                return new[] { new XlsbRecordBlockEdit(BrtBeginMergeCells, BrtEndMergeCells,
                    XlsbWorksheetGeometryPlan.CreateMergeRecords(XlsbWorksheetGeometryPlan.ReadMergedRanges(_worksheet, _sheet.Name))) };
            });
        }
        XlsbWriteLoss.TryWrite(XlsbWriteLoss.Codes.Layout, _sheet, () => AddRows(newHeight, newHeight != defaultHeight));
    }

    private void AddRows(double defaultHeight, bool heightChanged) {
        Dictionary<int, XlsbRowInfo> loaded = _source.Rows.ToDictionary(static row => row.Row - 1);
        var removed = new HashSet<int>(loaded.Keys);
        var present = new HashSet<int>();
        var changed = new Dictionary<int, byte[]>();
        foreach (ExcelGridRow row in _sheet.GetOrCreateSheetData().Rows) {
            int index = XlsbWorksheetGeometryPlan.ReadRowIndex(row, _sheet.Name);
            if (!present.Add(index)) throw new NotSupportedException($"Native XLSB rewriting found row {index + 1} twice on worksheet '{_sheet.Name}'.");
            removed.Remove(index);
            loaded.TryGetValue(index, out XlsbRowInfo? source);
            // A row without a height of its own stores the default one.
            if (heightChanged && row.Height == null || !XlsbWorksheetGeometryProjector.MatchesRow(row, source)) {
                changed.Add(index, XlsbWorksheetGeometryPlan.CreateRowProperties(row, _cellFormatCount, _sheet.Name, defaultHeight));
            }
        }
        RowProperties = changed;
        RemovedRows = removed;
    }

    /// <summary>Replaces the view of the first workbook window and keeps the views of the others.</summary>
    private IReadOnlyList<XlsbGeneratedRecord> CreateViews() {
        var created = new List<XlsbGeneratedRecord>();
        XlsbWorksheetGeometryPlan.AppendPaneRecord(created, Single("sheetViews"), _sheet.Name);
        XlsbRecord[] source = _records.Value.SkipWhile(static record => record.Type != BrtBeginWsViews).TakeWhile(static record => record.Type != BrtEndWsViews).ToArray();
        if (source.Length == 0) return created;
        IEnumerable<XlsbGeneratedRecord> view = created.Skip(1).Take(Math.Max(0, created.Count - 2));
        var result = new List<XlsbGeneratedRecord> { Copy(source[0]) };
        bool replaced = false;
        for (int index = 1; index < source.Length; index++) {
            if (replaced || source[index].Type != BrtBeginWsView || BitConverter.ToUInt32(source[index].Data, 26) != 0U) {
                result.Add(Copy(source[index]));
                continue;
            }
            replaced = true;
            var future = new List<XlsbGeneratedRecord>();
            for (int depth = 0; ++index < source.Length && source[index].Type != BrtEndWsView;) {
                if (source[index].Type == BrtFRTBegin) depth++;
                if (depth != 0) future.Add(Copy(source[index]));
                if (source[index].Type == BrtFRTEnd) depth--;
            }
            XlsbGeneratedRecord[] records = view.ToArray();
            if (records.Length == 0) continue;
            result.AddRange(records.Take(records.Length - 1));
            result.AddRange(future);
            result.Add(records[records.Length - 1]);
        }
        if (!replaced) result.InsertRange(1, view);
        if (result.Count == 1) return Array.Empty<XlsbGeneratedRecord>();
        result.Add(new XlsbGeneratedRecord(BrtEndWsViews, Array.Empty<byte>()));
        return result;

        static XlsbGeneratedRecord Copy(XlsbRecord record) => new(record.Type, record.Data);
    }

    private void AddProperties() {
        if (XlsbWorksheetPropertiesProjector.Matches(_worksheet, _source.Properties)) return;
        Edit(XlsbWriteLoss.Codes.SheetProperties, () => {
            OfficeXmlNode properties = Single(XlsbWorksheetPropertiesProjector.ElementName);
            string? loadedName = _source.Properties?.CodeName;
            // A macro project refers to the worksheet by this name.
            if (!string.IsNullOrEmpty(loadedName) && properties.Attribute("codeName") is { Length: > 0 } codeName && codeName != loadedName) {
                throw new NotSupportedException($"Native XLSB rewriting cannot change the code name of worksheet '{_sheet.Name}'. Save as .xlsx to retain that change.");
            }
            using var output = new MemoryStream();
            XlsbWorksheetPropertiesWriter.Write(output, properties, _sheet.Name, string.IsNullOrEmpty(loadedName) ? null : loadedName);
            return new[] { new XlsbRecordBlockEdit(BrtWsProp, BrtWsProp, ToGenerated(output)) };
        });
    }

    private void AddProtection() {
        if (XlsbWorksheetProtectionProjector.Matches(_worksheet, _source.Protection)) return;
        Edit(XlsbWriteLoss.Codes.SheetProtection, () => {
            OfficeXmlNode protection = Single(XlsbWorksheetProtectionProjector.ElementName);
            bool strongPassword = _records.Value.Any(static record => record.Type == BrtSheetProtectionIso);
            if (strongPassword && protection.Exists) throw StrongPassword($"worksheet '{_sheet.Name}'");
            using var output = new MemoryStream();
            XlsbWorksheetProtectionWriter.Write(output, protection);
            var edit = new XlsbRecordBlockEdit(BrtSheetProtection, BrtSheetProtection, ToGenerated(output));
            return strongPassword
                ? new[] { new XlsbRecordBlockEdit(BrtSheetProtectionIso, BrtSheetProtectionIso, Array.Empty<XlsbGeneratedRecord>()), edit }
                : new[] { edit };
        });
    }

    /// <summary>Refuses to change protection whose password is stored as a hash that the document model doesn't show.</summary>
    internal static NotSupportedException StrongPassword(string owner) =>
        new($"Native XLSB rewriting cannot change the protection of {owner} because its password is kept as a native record. Remove the protection, or save as .xlsx to retain that change.");

    private void AddPrintSettings() {
        foreach ((string name, int begin, int end) in XlsbWorksheetPrintSettingsWriter.Elements) {
            OfficeXmlNode loaded = XlsbWorksheetPrintSettingsProjector.CreateLoaded(_worksheet, _source, name);
            if (XlsbWorksheetMarkup.MatchesChild(_worksheet, name, loaded)) continue;
            Edit(XlsbWriteLoss.Codes.PrintSettings, () => {
                OfficeXmlNode element = Single(name);
                string? printer = begin == BrtPageSetup ? element.Attribute(OfficeXmlNamespaces.Relationships, "id") : null;
                if (!string.IsNullOrEmpty(printer) && printer != _source.PageSetup?.PrinterSettingsRelationshipId) {
                    throw new NotSupportedException($"Native XLSB rewriting cannot add printer settings to worksheet '{_sheet.Name}'. Save as .xlsx to retain them.");
                }
                XlsbGeneratedRecord[] records = XlsbWorksheetPrintSettingsWriter.CreateRecords(_worksheet, name, _sheet.Name, string.IsNullOrEmpty(printer) ? null : printer);
                if (begin == BrtPageSetup && records.Length != 0 && loaded.Exists) KeepUnshownValues(element, loaded, records[0].Payload);
                return new[] { new XlsbRecordBlockEdit(begin, end, records) };
            });
        }
    }

    // A value that the model can't show, such as an unset paper size, stays as it was.
    private void KeepUnshownValues(OfficeXmlNode element, OfficeXmlNode loaded, byte[] payload) {
        byte[] source = _records.Value.First(static record => record.Type == BrtPageSetup).Data;
        foreach ((string name, int offset) in PageSetupValues) {
            if (!element.HasAttribute(name) && !loaded.HasAttribute(name)) Buffer.BlockCopy(source, offset, payload, offset, 4);
        }
    }

    private OfficeXmlNode Single(string name) {
        OfficeXmlNode element = _worksheet.Child(Spreadsheet, name);
        if (element.Exists && element.NextSiblingNamed(Spreadsheet, name).Exists) {
            throw new NotSupportedException($"Native XLSB rewriting requires at most one '{name}' element on worksheet '{_sheet.Name}'.");
        }
        return element;
    }

    private static XlsbGeneratedRecord[] ToGenerated(MemoryStream written) {
        written.Position = 0;
        return XlsbRecordReader.ReadAll(written).Select(static record => new XlsbGeneratedRecord(record.Type, record.Data)).ToArray();
    }
}
