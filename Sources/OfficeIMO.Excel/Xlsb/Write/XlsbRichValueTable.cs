using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel.Xlsb.Write;

/// <summary>
/// The value-metadata blocks for cells that show an error such as #SPILL!, a picture or linked data. A workbook with only
/// errors gets a rich value for each different one. With pictures or linked data, the document's rich value parts are copied
/// and the blocks name their entries. A rewrite keeps the blocks of the loaded file, which the records of unchanged cells
/// name, and adds the ones that are missing, unless the copied parts changed: then it numbers all of them again.
/// </summary>
internal sealed class XlsbRichValueTable {
    private readonly RichValueErrorLookup _errors;
    private readonly RichValueParts _parts;
    private readonly XlsbWorkbook? _source;
    private readonly Dictionary<string, uint> _blocks = new(StringComparer.Ordinal);
    private readonly List<RichValueError> _added = new();
    // For copied parts: by value-metadata index of the document, the rich value; and the blocks by rich value.
    private readonly bool _copies;
    private readonly uint?[] _values = Array.Empty<uint?>();
    private readonly Dictionary<uint, uint> _valueBlocks = new();
    private readonly List<uint> _addedValues = new();
    private readonly bool _refusesNew;
    // The copied parts changed, but the loaded ones have to stay.
    private readonly bool _refusesChanges;
    private bool _refused;
    private bool _addsDynamicArrays;

    internal XlsbRichValueTable(ExcelDocument document, XlsbWorkbook? source = null, XlsbRewriteParts? package = null) {
        ExcelPartRef workbook = ExcelPartRef.Workbook(document);
        _errors = RichValueErrorLookup.TryFromWorkbook(workbook);
        _parts = RichValueParts.Find(workbook);
        _source = source;
        DynamicArrayIndex = source == null ? XlsbCellMetadata.CreatedIndex
            : source.DynamicArrayBlocks.Count != 0 ? source.DynamicArrayBlocks.Min() : source.CellMetadataBlocks + 1U ?? 0U;
        _copies = _parts.IsCarried || source?.CarriedRichValues != null;
        _refusesNew = source?.HasUnreadableRichValues == true;
        if (!_copies) {
            for (int index = 0; index < source?.ValueMetadataBlocks.Count; index++) {
                uint error = source.ValueMetadataBlocks[index];
                if (error != 0U && !_blocks.ContainsKey(source.RichErrors[(int)error - 1].Key)) _blocks.Add(source.RichErrors[(int)error - 1].Key, (uint)index + 1U);
            }
            return;
        }

        ExcelPartRef metadata = workbook.FirstPartOfKind(ExcelPartKind.CellMetadata);
        uint?[]? values = metadata.IsNone ? _values : RichValueErrorLookup.TryRead<uint?[]?>(() => RichValueErrorLookup.ReadValueIndexes(metadata.Root), null);
        _values = values ?? _values;
        if (source == null) return;
        if (_parts.IsCarried && source.CarriedRichValues is { } carried
            && package!.Keeps(_parts.Copied.Select(static item => item.Part), source.RichValueParts.ConvertAll(static part => (part.Id, part.PartName)))) {
            for (int index = 0; index < source.ValueMetadataBlocks.Count; index++) {
                uint position = source.ValueMetadataBlocks[index];
                if (position != 0U && !_valueBlocks.ContainsKey(carried[(int)position - 1])) _valueBlocks.Add(carried[(int)position - 1], (uint)index + 1U);
            }
        } else if (values == null || source.HasOtherValueMetadata || source.ValueMetadataBlocks.Contains(0U)) {
            // Blocks that name something else, such as cube values or an unknown error, keep their numbers and can't be written again.
            _refusesNew = true;
            _refusesChanges = source.CarriedRichValues != null;
        } else {
            Renumbers = !_refusesNew;
        }
    }

    /// <summary>The one-based cell-metadata block for a dynamic array, or 0 when the metadata of the loaded file can't take one.</summary>
    internal uint DynamicArrayIndex { get; }

    /// <summary>Notes whether <paramref name="cells"/> need the block that marks a dynamic array to be added.</summary>
    internal void NoteDynamicArrays(IReadOnlyList<XlsbWriteCell> cells) =>
        _addsDynamicArrays |= _source!.DynamicArrayBlocks.Count == 0 && cells.Any(static cell => cell.CellMetadataIndex != 0U);

    /// <summary>Whether cells that are otherwise kept need the value-metadata block of <see cref="GetBlock"/> in place of their own.</summary>
    internal bool Renumbers { get; }

    /// <summary>The one-based block for what a cell's value metadata names, or 0 when it names nothing that can be written.</summary>
    internal uint GetBlock(uint? valueMetadata, bool isError) {
        if (_copies) return FindValue(valueMetadata) is uint value ? GetOrAdd(_valueBlocks, value, _addedValues, value) : 0U;
        return isError && _errors.Find(valueMetadata) is { IsSelfContained: true } error ? GetOrAdd(_blocks, error.Key, _added, error) : 0U;
    }

    private uint GetOrAdd<TKey, TValue>(Dictionary<TKey, uint> blocks, TKey key, List<TValue> added, TValue value) where TKey : notnull {
        if (blocks.TryGetValue(key, out uint block)) return block;
        if (_refusesNew) {
            _refused = true;
            return 0U;
        }
        added.Add(value);
        blocks.Add(key, block = (uint)((Renumbers ? 0 : _source?.ValueMetadataBlocks.Count ?? 0) + added.Count));
        return block;
    }

    private uint? FindValue(uint? valueMetadata) =>
        valueMetadata is uint index && index != 0U && index <= (uint)_values.Length ? _values[index - 1U] : null;

    /// <summary>Whether a cell still shows the rich value it was loaded with, or none if it was loaded without.</summary>
    internal bool Matches(XlsbCell source, uint? valueMetadata) {
        uint position = source.RichValueIndex;
        if (!_copies) return _errors.Find(valueMetadata)?.Key == (position == 0U ? null : _source!.RichErrors[(int)position - 1].Key);
        uint? value = FindValue(valueMetadata);
        // The cell keeps what it was loaded with, which may be another picture than the one it shows now.
        if (_refusesChanges && value != null && position != 0U) _refused = true;
        // The numbers of changed parts can't be compared. GetBlock then gives the cell its current rich value.
        return Renumbers || _refusesNew || position == 0U || _source!.CarriedRichValues == null
            ? value == null == (position == 0U) : value == _source.CarriedRichValues[(int)position - 1];
    }

    /// <summary>Adds the parts of a new package that the cells written so far need.</summary>
    internal void AppendParts(XlsbWorksheetPackageParts parts, bool dynamicArrays) {
        CopyParts(parts);
        if (dynamicArrays || _added.Count != 0 || _addedValues.Count != 0) Write(parts, dynamicArrays, readPart: null);
    }

    /// <summary>Adds the missing blocks to the metadata of a loaded package.</summary>
    internal void RewriteParts(XlsbRewriteParts package, string workbookPart, Func<string, byte[]> readPart, IDictionary<string, byte[]> replacements) {
        if (_refused) {
            XlsbWriteLoss.OmitOrRefuse(XlsbWriteLoss.Codes.CellValue, null,
                "The rich values of the loaded XLSB file or their metadata can't be read or changed, so errors such as #SPILL!, pictures and linked data can't be added to cells or changed. The cells keep what they were loaded with or show their plain value, such as #VALUE!, instead.");
        }
        if (_added.Count == 0 && _addedValues.Count == 0 && !_addsDynamicArrays && !Renumbers) return;
        string[] removed = Renumbers ? _source!.RichValueParts.ConvertAll(static part => part.Id).ToArray() : Array.Empty<string>();
        XlsbWorksheetPackageParts parts = package.Open(workbookPart, removed);
        if (Renumbers) CopyParts(parts);
        if (_added.Count != 0 || _addedValues.Count != 0 || _addsDynamicArrays || _source!.MetadataPartName != null) Write(parts, _addsDynamicArrays, readPart, replacements);
        package.Commit(parts, removed);
    }

    private void CopyParts(XlsbWorksheetPackageParts parts) {
        if (!_copies) return;
        var copier = new XlsbPartGraphCopier(parts, RichValueParts.InternalLinks, RichValueParts.ExternalLinks, "rich value", string.Empty, asStored: true);
        foreach ((string id, ExcelPartRef part) in _parts.Copied) parts.AddRelationship(part.NormalizedRelationshipType!, copier.Copy(part), id);
    }

    private void Write(XlsbWorksheetPackageParts parts, bool dynamicArrays, Func<string, byte[]>? readPart, IDictionary<string, byte[]>? replacements = null) {
        IReadOnlyList<uint> richValues = _addedValues;
        if (_added.Count != 0) {
            OfficeXmlNode values = Root(_source?.RichValuesPartName, "rvData"), structures = Root(_source?.RichStructuresPartName, "rvStructures");
            richValues = ExcelSheet.AppendRichValues(values, structures, _added);
            Store(_source?.RichValuesPartName, ExcelPartKind.RichValues, values);
            Store(_source?.RichStructuresPartName, ExcelPartKind.RichValueStructures, structures);
        }
        IReadOnlyList<XlsbRecord>? records = _source?.MetadataPartName is string name ? ReadRecords(readPart!(name)) : null;
        if (Renumbers && records != null) records = XlsbCellMetadata.WithoutRichValues(records);
        byte[] metadata = XlsbCellMetadata.Create(dynamicArrays, richValues, records);
        if (_source?.MetadataPartName is string existing) replacements![existing] = metadata;
        else Add(XlsbCellMetadata.PartName, XlsbCellMetadata.ContentType, XlsbCellMetadata.RelationshipType, metadata);

        OfficeXmlNode Root(string? partName, string element) => partName == null ? ExcelSheet.CreateRichRoot(element) : XlsbWorkbookReader.ParseRichData(readPart!(partName));

        void Store(string? partName, ExcelPartKind kind, OfficeXmlNode root) {
            byte[] content = root.OuterXmlPreservingMarkup();
            ExcelPackagePartType type = ExcelPackagePartTypes.Get(kind);
            if (partName != null) replacements![partName] = content;
            else Add("xl/richData/" + type.Name + type.Extension, type.ContentType!, type.RelationshipType, content);
        }

        void Add(string partName, string contentType, string relationshipType, byte[] content) {
            string extension = Path.GetExtension(partName);
            string free = parts.Names.TryReserve(partName) ? partName : parts.Names.Next(partName.Substring(0, partName.Length - extension.Length), extension);
            parts.AddPart(new XlsbGeneratedPart(free, contentType, content));
            parts.AddRelationship(relationshipType, free);
        }
    }

    private static IReadOnlyList<XlsbRecord> ReadRecords(byte[] part) {
        using var input = new MemoryStream(part, writable: false);
        return XlsbRecordReader.ReadAll(input);
    }
}
