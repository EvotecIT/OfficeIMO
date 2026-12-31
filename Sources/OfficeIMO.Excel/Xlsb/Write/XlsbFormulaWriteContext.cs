using OfficeIMO.Excel.LegacyXls.Write;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Model;

namespace OfficeIMO.Excel.Xlsb.Write;

/// <summary>Appends self-reference slots for edited formulas without changing the indexes used by retained native formulas.</summary>
internal sealed class XlsbFormulaWriteContext : IXlsbFormulaEncodingContext {
    private readonly ExcelDocument _document;
    private readonly XlsbWorkbook _source;
    private readonly XlsbSheetStructure _structure;
    private LegacyXlsExternSheetTable? _links;
    private LegacyXlsFormulaNameIndex? _names;
    private XlsbTableReferenceIndex? _tables;
    private readonly Dictionary<ushort, ushort> _mapped = new();
    private readonly XlsbFormulaShapes _shapes = new();
    private readonly List<(XlsbExternalLinkTable.Link? Link, int First, int Last)> _added = new(); // without a link: this workbook
    private readonly XlsbExternalReferences _otherWorkbooks;
    private readonly List<(string Name, bool Undefined)> _declaredNames = new();
    private readonly Dictionary<string, int> _declaredIndices = new(StringComparer.OrdinalIgnoreCase);
    private int _selfLink = -1;

    internal XlsbFormulaWriteContext(ExcelDocument document, XlsbWorkbook source, XlsbSheetStructure structure) {
        _document = document; _source = source; _structure = structure;
        _otherWorkbooks = new XlsbExternalReferences(ExternalLinks, ReferToLink);
    }

    internal XlsbExternalLinkTable ExternalLinks => _structure.ExternalLinks;

    internal XlsbSourceFormulas SourceFormulas => _structure.SourceFormulas;

    internal XlsbDefinedNameRewrite Names => _structure.Names;

    /// <summary>The workbook relationships of the links that the loaded workbook didn't have, once their parts are written.</summary>
    internal IReadOnlyDictionary<XlsbExternalLinkTable.Link, string> AddedLinkIds { get; set; } = new Dictionary<XlsbExternalLinkTable.Link, string>();

    public bool TryEncode(string text, string sheetName, out byte[] payload, out string? reason, bool arrayFormula = false, byte resultClass = 0) {
        var sheets = _document.Sheets.ToArray();
        // The table answers for this workbook's own sheets only, so what it says about links to others is not collected.
        if (_links == null) using (ExcelBinaryWriteLoss.BeginProbe(_document, xlsb: true)) _links = LegacyXlsExternSheetTable.Create(_document, sheets);
        if (_names == null) {
            var global = new Dictionary<string, uint>(StringComparer.OrdinalIgnoreCase);
            var local = new Dictionary<string, uint>(StringComparer.OrdinalIgnoreCase);
            for (int index = 0; index < _source.DefinedNames.Count; index++) {
                var name = _source.DefinedNames[index]; uint? mapped = _structure.References.Names[checked((uint)index + 1)];
                if (!mapped.HasValue) continue; uint id = mapped.Value;
                if (name.LocalSheetIndex == uint.MaxValue) global[name.Name] = id;
                else {
                    var binding = _structure.Bindings.FirstOrDefault(item => item.Original?.NativeIndex == name.LocalSheetIndex);
                    int current = binding == null ? -1 : Array.FindIndex(sheets, sheet => sheet.Name == binding.Name);
                    if (current >= 0) local[LegacyXlsFormulaNameIndex.CreateLocalKey(current, name.Name)] = id;
                }
            }
            uint next = KeptNames;
            foreach (XlsbDefinedNameSource name in _structure.Names.Added.Select(static item => item.Source)) {
                next++;
                if (name.Scope == uint.MaxValue) global[name.Name] = next;
                else local[LegacyXlsFormulaNameIndex.CreateLocalKey((int)name.Scope, name.Name)] = next;
            }
            foreach (XlsbDefinedNameSource name in _structure.Names.LeftOut.Select(static item => item.Source)) {
                if (name.Scope != uint.MaxValue) local[LegacyXlsFormulaNameIndex.CreateLocalKey((int)name.Scope, name.Name)] = XlsbNewWorkbookFormulaContext.LeftOutName;
            }
            _names = new LegacyXlsFormulaNameIndex(global, local, _links);
        }
        int sheetIndex = Array.FindIndex(sheets, sheet => sheet.Name == sheetName);
        _tables ??= CreateTableIndex(sheets);
        bool result = XlsbFormulaEncoder.TryEncode(text, _names, sheetIndex,
            MapReference, out payload, out reason, arrayFormula, resultClass, Declare, _tables, _otherWorkbooks, _shapes);
        return result;
    }

    internal XlsbSheet? SourceSheet(ExcelSheet sheet) =>
        _structure.Bindings.First(binding => binding.Name == sheet.Name).Original is { } original ? _source.Sheets[original.NativeIndex] : null;

    private XlsbTableReferenceIndex CreateTableIndex(IReadOnlyList<ExcelSheet> sheets) {
        XlsbTableReferenceIndex index = XlsbTableReferenceIndex.Create(sheets.Where(sheet => !Kept.Contains(sheet.Name, XlsbWriteLoss.Codes.Table)));
        foreach (ExcelSheet sheet in sheets.Where(sheet => Kept.Contains(sheet.Name, XlsbWriteLoss.Codes.Table))) {
            foreach (XlsbTable table in SourceSheet(sheet)?.Tables.Values.Where(static table => table.IsProjected) ?? Enumerable.Empty<XlsbTable>()) index.Add(table, sheet.Name);
        }
        return index;
    }

    /// <summary>Edited content that stays as it was loaded.</summary>
    internal XlsbKeptContent Kept => _structure.Kept;

    private uint KeptNames => (uint)_structure.References.Names.Count(static item => item.Value.HasValue);

    /// <summary>Forgets the positions of names, which change when an added name is left out.</summary>
    internal void ResetNames() {
        _names = null;
        _shapes.Clear();
        _declaredNames.Clear();
        _declaredIndices.Clear();
    }

    // A function the workbook doesn't declare yet gets a name after the kept and added ones.
    private uint? Declare(string name, bool undefined) {
        for (int index = 0; index < _source.DefinedNames.Count; index++) {
            XlsbDefinedName definedName = _source.DefinedNames[index];
            if ((XlsbFutureFunctions.IsFutureFunctionName(definedName) || XlsbFutureFunctions.IsDeclaredNameRecord(definedName))
                && string.Equals(definedName.Name, name, StringComparison.OrdinalIgnoreCase)
                && _structure.References.Names.TryGetValue(checked((uint)index + 1), out uint? mapped)) return mapped;
        }
        if (!_declaredIndices.TryGetValue(name, out int added)) {
            if (!XlsbNewWorkbookFormulaContext.CanDeclare(name, _document, _structure.Names.LeftOut.Select(static item => item.Source))) return null;
            added = _declaredNames.Count;
            _declaredNames.Add((name, undefined));
            _declaredIndices.Add(name, added);
        }
        return checked(KeptNames + (uint)_structure.Names.Added.Count + (uint)added + 1U);
    }

    public bool MatchesSource(string? source, string? current) => SourceFormulas.Matches(source, current);

    public XlsbWriteCell RebindSourceCell(XlsbWriteCell cell) {
        if (cell.SourceRecordType == null || cell.SourceRecordData == null || !_structure.References.HasMoves) return cell;
        byte[] data = XlsbFormulaRecordRebinder.Rebind(cell.SourceRecordType.Value, cell.SourceRecordData, _structure.References);
        return new XlsbWriteCell(cell.Row, cell.Column, cell.StyleIndex, cell.Kind, cell.Value, cell.FormulaPayload, cell.SourceRecordType, data) {
            KeepsSourceMetadata = cell.KeepsSourceMetadata, ReplacesValueMetadata = cell.ReplacesValueMetadata, ValueMetadataIndex = cell.ValueMetadataIndex };
    }

    public byte[] RebindSourceFormula(byte[] payload) => _structure.References.HasMoves
        ? XlsbFormulaRecordRebinder.RebindCellFormulaPayload(payload, _structure.References) : payload;

    private ushort MapReference(ushort generated) {
        if (_mapped.TryGetValue(generated, out ushort mapped)) return mapped;
        int from = 2 + generated * 6;
        if (from > _links!.Payload.Length - 6 || (_links.Payload[from] | _links.Payload[from + 1]) != 0) throw new InvalidDataException("Invalid generated XLSB reference index.");
        int first = _links.Payload[from + 2] | _links.Payload[from + 3] << 8;
        int last = _links.Payload[from + 4] | _links.Payload[from + 5] << 8;
        mapped = ReferToSheets(first, last);
        _mapped.Add(generated, mapped);
        return mapped;
    }

    /// <summary>The self-reference entry of one worksheet, added when the workbook has none.</summary>
    internal ushort ReferToSheet(int sheet) => ReferToSheets(sheet, sheet);

    private ushort ReferToSheets(int first, int last) {
        if (_selfLink < 0) {
            _selfLink = Enumerable.Range(0, _source.SelfSupportingLinks.Count).Where(index => _source.SelfSupportingLinks[index]).DefaultIfEmpty(-1).First();
            if (_selfLink < 0) _selfLink = _source.SelfSupportingLinks.Count;
        }
        var sheets = _document.Sheets.ToArray();
        if (first >= sheets.Length || last >= sheets.Length) throw new InvalidDataException("Invalid generated self-reference.");
        first = _structure.Bindings.Single(binding => binding.Name == sheets[first].Name).Index;
        last = _structure.Bindings.Single(binding => binding.Name == sheets[last].Name).Index;
        int Rebind(int index) => _structure.Bindings.FirstOrDefault(binding => binding.Original?.NativeIndex == index)?.Index ?? -1;
        for (int index = 0; index < _source.ExternalSheetReferences.Count; index++) {
            var old = _source.ExternalSheetReferences[index];
            if (old.SupportingLinkIndex == _selfLink && Rebind(old.FirstSheetIndex) == first && Rebind(old.LastSheetIndex) == last) {
                return checked((ushort)index);
            }
        }
        return Add(null, first, last);
    }

    private ushort ReferToLink(XlsbExternalLinkTable.Link link, int first, int last) {
        for (int index = 0; link.Source != null && index < _source.ExternalSheetReferences.Count; index++) {
            XlsbExternalSheetReference old = _source.ExternalSheetReferences[index];
            if (link.MapSheet(old.FirstSheetIndex) == first && link.MapSheet(old.LastSheetIndex) == last && _source.FindExternalLink(old) == link.Source) return checked((ushort)index);
        }
        return Add(link, first, last);
    }

    private ushort Add(XlsbExternalLinkTable.Link? link, int first, int last) {
        int added = _added.IndexOf((link, first, last));
        if (added < 0) { added = _added.Count; _added.Add((link, first, last)); }
        return checked((ushort)(_source.ExternalSheetReferences.Count + added));
    }

    /// <summary>Writes the self references and names that formulas and edits added to the workbook part.</summary>
    internal byte[] CompleteWorkbook(byte[] original, long maximumBytes) => CompleteNames(CompleteReferences(original, maximumBytes), maximumBytes);

    private byte[] CompleteNames(byte[] original, long maximumBytes) {
        const int BrtName = 39, BrtEndBundleShs = 144, BrtEndExternals = 354;
        if (!_structure.Names.HasRecords && _declaredNames.Count == 0) return original;
        using var input = new MemoryStream(original);
        IReadOnlyList<XlsbRecord> records = XlsbRecordReader.ReadAll(input);
        // Names follow the external references, or the sheets of a workbook without any.
        int after = records.Select(static (record, index) => record.Type is BrtName or BrtEndBundleShs or BrtEndExternals ? index : -1).Max();
        if (after < 0) throw new InvalidDataException("The native XLSB workbook has no insertion point for defined names.");
        int[] kept = _structure.References.Names.Where(static item => item.Value.HasValue).OrderBy(static item => item.Value).Select(static item => (int)item.Key - 1).ToArray();
        using var output = new ExcelMemoryLimitStream(maximumBytes);
        int name = 0;
        for (int index = 0; index < records.Count; index++) {
            byte[] payload = records[index].Data;
            if (records[index].Type == BrtName) payload = _structure.Names.Changed(kept[name++]) ?? payload;
            XlsbRecordWriter.Write(output, records[index].Type, payload);
            if (index != after) continue;
            foreach (XlsbDefinedNameRewrite.Name added in _structure.Names.Added) XlsbRecordWriter.Write(output, BrtName, added.Record!);
            foreach (var item in _declaredNames) XlsbRecordWriter.Write(output, BrtName, XlsbDefinedNameWriter.CreateDeclaredPayload(item));
        }
        return output.ToArray();
    }

    private byte[] CompleteReferences(byte[] original, long maximumBytes) {
        var removed = new HashSet<string>(ExternalLinks.Removed(_source).Select(static link => link.RelationshipId), StringComparer.Ordinal);
        if (_added.Count == 0 && AddedLinkIds.Count == 0 && removed.Count == 0 && !ExternalLinks.Written.Any(static link => link.SheetPositions != null)) return original;
        using var input = new MemoryStream(original); var records = XlsbRecordReader.ReadAll(input);
        var tables = records.Where(record => record.Type == 362).ToArray();
        if (tables.Length > 1) throw new NotSupportedException("The native XLSB external-sheet table must be consolidated before appending references.");
        byte[] old = tables.Length == 0 ? new byte[4] : tables[0].Data;
        int oldCount = checked((int)Read(old, 0));
        if (old.Length != 4 + checked(oldCount * 12) || oldCount != _source.ExternalSheetReferences.Count || oldCount + _added.Count > ushort.MaxValue)
            throw new InvalidDataException("The native XLSB external-sheet table is invalid or full.");
        byte[] combined = new byte[checked(old.Length + _added.Count * 12)]; Buffer.BlockCopy(old, 0, combined, 0, old.Length);
        Put(combined, 0, checked((uint)(oldCount + _added.Count)));
        // Supporting links keep their order: the kept ones, this workbook when it had no entry, then the new links.
        var positions = new List<int>();
        int links = 0;
        foreach (string? id in _source.SupportingLinkIds) positions.Add(id != null && removed.Contains(id) ? -1 : links++);
        int self = Enumerable.Range(0, positions.Count).Where(index => _source.SelfSupportingLinks[index]).DefaultIfEmpty(-1).First();
        bool addsSelf = self < 0 && (removed.Count != 0 || _added.Any(static item => item.Link == null));
        self = self >= 0 ? positions[self] : addsSelf ? links++ : -1;
        XlsbExternalLinkTable.Link[] addedLinks = ExternalLinks.Written.Where(AddedLinkIds.ContainsKey).ToArray();
        for (int offset = 4; offset < old.Length; offset += 12) {
            uint link = Read(old, offset);
            if (link >= positions.Count) continue;
            if (positions[(int)link] >= 0) {
                Put(combined, offset, (uint)positions[(int)link]);
                if (ExternalLinks.Find(_source.FindExternalLink(_source.ExternalSheetReferences[(offset - 4) / 12])) is not { SheetPositions: not null } moved) continue;
                // The sheets of a link follow the same order as before or a new one; an area without its first or last sheet stands for #REF!.
                int first = moved.MapSheet(unchecked((int)Read(old, offset + 4))), last = moved.MapSheet(unchecked((int)Read(old, offset + 8)));
                if (first < -1 && last < -1) continue;
                if (first < 0 || last < first) first = last = -1;
                Put(combined, offset + 4, unchecked((uint)first)); Put(combined, offset + 8, unchecked((uint)last));
                continue;
            }
            // Formulas refer to entries by position, so an entry of a removed link stays and stands for #REF!.
            Put(combined, offset, checked((uint)self)); Put(combined, offset + 4, uint.MaxValue); Put(combined, offset + 8, uint.MaxValue);
        }
        for (int index = 0; index < _added.Count; index++) {
            int to = old.Length + index * 12;
            XlsbExternalLinkTable.Link? link = _added[index].Link;
            int position = link == null ? self : link.Source == null ? links + Array.IndexOf(addedLinks, link)
                : positions[_source.SupportingLinkIds.ToList().IndexOf(link.Source.RelationshipId)];
            Put(combined, to, checked((uint)position));
            Put(combined, to + 4, unchecked((uint)_added[index].First)); Put(combined, to + 8, unchecked((uint)_added[index].Last));
        }
        bool hasExternals = records.Any(record => record.Type == 353), written = false;
        int supporting = 0;
        using var output = new ExcelMemoryLimitStream(maximumBytes);
        void WriteLinks() {
            if (addsSelf) XlsbRecordWriter.Write(output, 357);
            foreach (XlsbExternalLinkTable.Link link in addedLinks) {
                using var id = new MemoryStream();
                XlsbPayloadWriter.WriteWideString(id, AddedLinkIds[link]);
                XlsbRecordWriter.Write(output, 355, id.ToArray());
            }
            XlsbRecordWriter.Write(output, 362, combined); written = true;
        }
        foreach (var record in records) {
            if (record.Type is 355 or 357 or 358 or 667 && positions[supporting++] < 0) continue;
            if (record.Type == 362) { WriteLinks(); continue; }
            if (record.Type == 354 && !written) WriteLinks();
            XlsbRecordWriter.Write(output, record.Type, record.Data);
            if (record.Type == 144 && !hasExternals) {
                XlsbRecordWriter.Write(output, 353); WriteLinks(); XlsbRecordWriter.Write(output, 354);
            }
        }
        if (!written) throw new InvalidDataException("The native XLSB workbook has no insertion point for external references.");
        return output.ToArray();
    }

    private static uint Read(byte[] bytes, int offset) {
        if (offset > bytes.Length - 4) throw new InvalidDataException("A native XLSB external-sheet count is truncated.");
        return (uint)(bytes[offset] | bytes[offset + 1] << 8 | bytes[offset + 2] << 16 | bytes[offset + 3] << 24);
    }
    private static void Put(byte[] bytes, int offset, uint value) { for (int index = 0; index < 4; index++) bytes[offset + index] = (byte)(value >> (index * 8)); }
}
