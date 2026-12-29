using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel.Xlsb.Write;

/// <summary>
/// The value-metadata blocks for cells that show an error such as #SPILL!. A rewrite keeps the blocks of the loaded file,
/// which the records of unchanged cells name, and adds the ones that are missing.
/// </summary>
internal sealed class XlsbRichErrorTable {
    private readonly RichValueErrorLookup _errors;
    private readonly XlsbWorkbook? _source;
    private readonly Dictionary<string, uint> _blocks = new(StringComparer.Ordinal);
    private readonly List<RichValueError> _added = new();
    private bool _refused;

    internal XlsbRichErrorTable(ExcelDocument document, XlsbWorkbook? source = null) {
        _errors = RichValueErrorLookup.TryFromWorkbook(ExcelPartRef.Workbook(document));
        _source = source;
        for (int index = 0; index < source?.ValueMetadataBlocks.Count; index++) {
            uint error = source.ValueMetadataBlocks[index];
            if (error != 0U && !_blocks.ContainsKey(source.RichErrors[(int)error - 1].Key)) _blocks.Add(source.RichErrors[(int)error - 1].Key, (uint)index + 1U);
        }
    }

    /// <summary>The one-based block for the error a cell's value metadata names, or 0 when it names none.</summary>
    internal uint GetBlock(uint? valueMetadata) {
        if (_errors.Find(valueMetadata) is not { IsSelfContained: true } error) return 0U;
        if (!_blocks.TryGetValue(error.Key, out uint block)) {
            if (_source?.HasUnreadableRichValues == true) {
                _refused = true;
                return 0U;
            }
            _added.Add(error);
            _blocks.Add(error.Key, block = (uint)((_source?.ValueMetadataBlocks.Count ?? 0) + _added.Count));
        }
        return block;
    }

    /// <summary>Whether a cell still shows the error it was loaded with, or none if it was loaded without.</summary>
    internal bool Matches(XlsbCell source, uint? valueMetadata) =>
        _errors.Find(valueMetadata)?.Key == (source.RichErrorIndex == 0U ? null : _source!.RichErrors[(int)source.RichErrorIndex - 1].Key);

    /// <summary>Adds the parts of a new package that the cells written so far need.</summary>
    internal void AppendParts(XlsbWorksheetPackageParts parts, bool dynamicArrays) {
        if (!dynamicArrays && _added.Count == 0) return;
        Write(parts, dynamicArrays, readPart: null);
    }

    /// <summary>Adds the missing blocks to the metadata of a loaded package.</summary>
    internal void RewriteParts(XlsbRewriteParts package, string workbookPart, Func<string, byte[]> readPart, IDictionary<string, byte[]> replacements) {
        if (_refused) {
            XlsbWriteLoss.OmitOrRefuse(XlsbWriteLoss.Codes.CellValue, null,
                "The rich values of the loaded XLSB file or their metadata can't be read, so errors such as #SPILL! can't be added to them. The cells show #VALUE! instead.");
        }
        if (_added.Count == 0) return;
        XlsbWorksheetPackageParts parts = package.Open(workbookPart, Array.Empty<string>());
        Write(parts, dynamicArrays: false, readPart, replacements);
        package.Commit(parts, Array.Empty<string>());
    }

    private void Write(XlsbWorksheetPackageParts parts, bool dynamicArrays, Func<string, byte[]>? readPart, IDictionary<string, byte[]>? replacements = null) {
        IReadOnlyList<uint> richValues = Array.Empty<uint>();
        if (_added.Count != 0) {
            OfficeXmlNode values = Root(_source?.RichValuesPartName, "rvData"), structures = Root(_source?.RichStructuresPartName, "rvStructures");
            richValues = ExcelSheet.AppendRichValues(values, structures, _added);
            Store(_source?.RichValuesPartName, ExcelPartKind.RichValues, values);
            Store(_source?.RichStructuresPartName, ExcelPartKind.RichValueStructures, structures);
        }
        byte[] metadata = XlsbCellMetadata.Create(dynamicArrays, richValues, _source?.MetadataPartName is string name ? ReadRecords(readPart!(name)) : null);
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
