using System.Data;
using System.Globalization;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

/// <summary>Compiles the data-affecting classic report records separately from printed layout.</summary>
internal sealed class CrystalReportProgram {
    private const ushort Schema = 0x0700;
    private static readonly byte[] NoPrompts = new byte[32];
    private static readonly StringComparer GroupComparer =
        StringComparer.Create(CultureInfo.GetCultureInfo("en-US"), ignoreCase: false);
    private readonly CrystalSavedIndexCatalog _catalog;
    private readonly OfficeLegacyImportLimits _limits;
    private readonly List<ReportRecordSum> _sums = new();
    private readonly List<string> _orderGuards = new();
    private readonly HashSet<int> _formulaSlots = new();
    private ReportRecordGroup? _group;
    private Func<DataRow, bool>? _include;
    private int _remainingCharacters;

    private CrystalReportProgram(CrystalSavedIndexCatalog catalog, OfficeLegacyImportLimits limits) {
        _catalog = catalog;
        _limits = limits;
        _remainingCharacters = limits.MaxTextCharacters;
    }

    internal static ReportDataset Read(byte[] definition, CrystalSavedIndexCatalog catalog, OfficeLegacyImportLimits limits,
        CancellationToken cancellationToken) {
        try {
            return new CrystalReportProgram(catalog, limits).Compile(definition, cancellationToken);
        } catch (NotSupportedException exception) {
            throw new ReportException("CRYSTAL_DATA_UNSUPPORTED", "Contents", exception.Message, exception);
        }
    }

    private ReportDataset Compile(byte[] definition, CancellationToken token) {
        var records = new CrystalRecordReader(definition);
        bool reportOptions = false;
        bool promptOptions = false;
        bool groupName = false;
        while (records.Remaining != 0) {
            token.ThrowIfCancellationRequested();
            var record = records.ReadRecord(out ushort tag, out ushort? schema);
            if (tag == 0x0029) throw Unsupported("Explicit record sorting");
            if (tag == 0x007a && schema == 0x0701) throw Unsupported("Report parameters");
            Require(schema == Schema || (schema == 0x0701 && tag is 0x0043 or 0x0044 or 0x0061 or 0x0062),
                $"Definition schema for record {tag:x4}");
            switch (tag) {
                case 0x00e5:
                    Require(_group is null, "Multiple groups");
                    _group = ReadGroup(record);
                    break;
                case 0x0077:
                    ReadFormula(record);
                    break;
                case 0x007f:
                    ReadSummary(record);
                    break;
                case 0x0079:
                    Require(!groupName, "Multiple group names");
                    var nameMetadata = record.ReadRecord(0x0071, Schema);
                    Require(nameMetadata.Matches([0, 0, 0, 1, 0, 11, 0, 31, 0, 0, 0, 1, 0, 0, 0, 0, 62])
                        && record.Matches([0, 0, 0, 0, 0, 0, 1, 0]), "Group name metadata");
                    groupName = true;
                    break;
                case 0x018b:
                    Require(record.ReadInt32() == 0 && record.Remaining == 0, "Interactive sort override");
                    break;
                case 0x0160: // ReportOptions
                    Require(!reportOptions && ReadReportOptions(record), "Unqualified report options");
                    reportOptions = true;
                    break;
                case 0x016d:
                    Require(!promptOptions && record.Matches(NoPrompts), "Report prompts");
                    promptOptions = true;
                    break;
                // Definition framing, inert database descriptors and saved-data and authoring metadata.
                case 0x0001: case 0x0002: case 0x0043: case 0x0044: case 0x0061: case 0x0062:
                case 0x0064: case 0x0065: case 0x006f: case 0x0070: case 0x0073: case 0x0078:
                case 0x0114: case 0x0115: case 0x0116: case 0x0117: case 0x0142: case 0x015f:
                case 0x016a: case 0x016b: case 0x0178: case 0x0179: case 0x017a: case 0x017b:
                case 0x017c: case 0x0189: case 0x018a: case 0x018c: case 0x018f:
                // Printable objects, bands and formatting do not add records to the tabular export.
                case 0x0008: case 0x0066: case 0x0067: case 0x006c:
                case >= 0x0082 and <= 0x009d and not 0x008c: case 0x009f: case 0x00a0:
                case 0x00a5: case 0x00a6: case 0x00be: case >= 0x00c0 and <= 0x00c3:
                case 0x00e6: case 0x00ea: case 0x00eb: case 0x00ed: case 0x00ef: case 0x00f1:
                case 0x00f3: case 0x00f5: case 0x00f7: case 0x00f9: case 0x00fb: case 0x00fd:
                case 0x00ff: case 0x0101: case 0x0102: case 0x0108: case 0x0109: case 0x010a: case 0x010b:
                case >= 0x010d and <= 0x0110: case 0x0112: case 0x0166: case 0x018e:
                    break;
                default:
                    throw Unsupported($"Definition record {tag:x4}");
            }
        }

        Require(reportOptions && promptOptions && _formulaSlots.Contains(1) && _formulaSlots.Contains(2)
            && _formulaSlots.Contains(23), "Missing report options or selection records");
        Require(groupName == (_group is not null), "Unmatched group name metadata");
        Require(_group is null ? _orderGuards.Count == 0 && !_sums.Any(sum => sum.InGroup)
            : _orderGuards.Count == 1 && _orderGuards[0] == _group.Field, "Conditional group order or unresolved summary scope");
        var fields = _catalog.Fields.ToDictionary(field => field.Name, field => field.Name, StringComparer.Ordinal);
        var types = _catalog.Fields.ToDictionary(field => field.Name, field => field.ClrType, StringComparer.Ordinal);
        var execution = new ReportRecordExecution(_include, _group, _sums);
        return new ReportDataset(CrystalLayoutReader.DatasetName, fields, types, execution);
    }

    private ReportRecordGroup ReadGroup(CrystalRecordReader record) {
        var field = Resolve(ReadReference(record));
        Require(field.Type == CrystalSavedFieldType.String && record.ReadNarrow() == 0,
            "Non-text group or group intervals");
        int direction = record.ReadNarrow();
        Require(direction == 0 && record.ReadNarrow() == 0, "Non-ascending group order");
        ReadString(record); // Inactive catch-all labels are still serialized when there is no Top N limit.
        Require(record.ReadUInt16() == 0 && record.ReadUInt16() == 1, "Top N group selection");
        ReadString(record);
        var name = ReadReference(record);
        Require(name == ("Group #1 Name", 4, 0), "Nonstandard group name reference");
        Require(ReadReference(record) == ("@Group #1 Order", 1, 0), "Unqualified group direction reference");
        Require(record.ReadUInt16() == 0xffff && record.ReadUInt16() == 0, "Alternative group order");
        for (int i = 0; i < 4; i++) Require(record.ReadUInt16() == 0, "Suppressed or custom group values");
        ReadUnset(record);
        Require(record.ReadUInt16() == 0, "Hierarchical groups");
        ReadUnset(record);
        ReadUnset(record);
        Require(record.ReadNarrow() == 0 && record.ReadInt32() == 0 && record.ReadInt32() == 0
            && record.ReadUInt16() == 0 && record.ReadUInt16() == 0, "Custom group ordering");
        ReadUnset(record);
        Require(record.ReadUInt16() == 0, "Custom group ordering");
        ReadUnset(record);
        record.Skip(2); // Reserved producer word.
        Require(record.ReadUInt16() == 0 && record.ReadInt32() == 0 && record.ReadInt32() == 0
            && record.ReadNarrow() == 0 && record.Remaining == 0, "Extended group options");
        return new ReportRecordGroup(field.Name, GroupComparer);
    }

    private void ReadFormula(CrystalRecordReader wrapper) {
        var formula = wrapper.ReadRecord(0x0076, Schema);
        var metadata = formula.ReadRecord(0x0071, Schema);
        string name = ReadString(metadata);
        int references = formula.ReadUInt16();
        Require(references <= 1, "Formula with multiple dependencies");
        var reference = references == 1 ? ReadReference(formula) : (string.Empty, -1, -1);
        string source = ReadString(formula, allowWhitespace: true).Trim();
        int kind = formula.ReadNarrow();
        string expectedName = kind switch {
            1 => "Record Selection",
            2 => "Group Selection",
            5 => "Group #1 Order",
            23 => "Saved Data Selection",
            _ => string.Empty
        };
        Require(expectedName.Length != 0 && name == expectedName && _formulaSlots.Add(kind), "Formula name or slot");
        Require(kind == 5
            ? metadata.Matches([6, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8])
            : metadata.Matches([8, 0, 2, 0, 0, 0, 1, 0, 0, 0, 0, 2]), "Formula value metadata");
        byte hasSource = source.Length == 0 ? (byte)0 : (byte)1;
        byte hasRecordSelection = kind == 1 ? hasSource : (byte)0;
        Require(formula.Matches([0, 0, hasSource, 0, 0, 0, 0, 0, 0, 0, hasRecordSelection, 0, 0, 0, 0, 0, 0, 0, 0])
            && wrapper.Matches([0, 0, 0, 0]), "Formula attributes");
        if (source.Length == 0) {
            Require(references == 0, "Empty formula with dependencies");
            return;
        }

        var field = Resolve(reference);
        if (kind == 5) {
            Require(source == "if IsNull ({" + field.Name + "})\r\nthen 2\r\nelse 2", "Dynamic group direction");
            _orderGuards.Add(field.Name);
            return;
        }
        Require(kind == 1 && field.Type == CrystalSavedFieldType.String && _include is null, "Selection formula");
        string prefix = "{" + field.Name + "}";
        Require(source.StartsWith(prefix, StringComparison.Ordinal), "Selection field reference");
        string operation = source.Substring(prefix.Length).TrimStart();
        Require(operation.StartsWith("=", StringComparison.Ordinal), "Selection comparison operator");
        string literal = operation.Substring(1).Trim();
        Require(literal.Length >= 2 && literal[0] == '"' && literal[literal.Length - 1] == '"'
            && literal.IndexOf('"', 1) == literal.Length - 1 && literal.IndexOf('\\') < 0, "Selection string literal");
        string value = literal.Substring(1, literal.Length - 2);
        _include = row => row[field.Name] is string text && string.Equals(text, value, StringComparison.Ordinal);
    }

    private void ReadSummary(CrystalRecordReader wrapper) {
        var summary = wrapper.ReadRecord(0x007e, Schema);
        var metadata = summary.ReadRecord(0x0071, Schema);
        Require(summary.ReadNarrow() == 0 && summary.ReadNarrow() == 0 && summary.ReadUInt16() == 0, "Non-sum summary");
        var field = Resolve(ReadReference(summary));
        Require(field.Type is CrystalSavedFieldType.Number or CrystalSavedFieldType.Currency or CrystalSavedFieldType.Int32,
            "Non-numeric summary");
        Require(metadata.Matches([0, 0, 0, 1, 0, (byte)field.Type, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8]),
            "Summary type metadata");
        ReadUnset(summary);
        Require(summary.ReadUInt16() == 0 && summary.ReadNarrow() == 0 && summary.ReadNarrow() == 0
            && summary.Remaining == 0 && wrapper.ReadUInt16() == 1, "Conditional or percentage summary");
        int level = wrapper.ReadUInt16();
        Require(level is 0 or 1 && wrapper.Remaining == 0, "Unsupported summary scope");
        _sums.Add(new ReportRecordSum(_sums.Count, field.Name, level != 0));
    }

    private CrystalSavedIndexCatalog.Field Resolve((string Name, int Pool, int Index) reference) {
        Require(reference.Pool == 0 && (uint)reference.Index < (uint)_catalog.Fields.Count
            && _catalog.Fields[reference.Index].Name == reference.Name, "Unresolved database reference");
        return _catalog.Fields[reference.Index];
    }

    private void ReadUnset(CrystalRecordReader reader) =>
        Require(ReadReference(reader) == (string.Empty, 0, 0xffff), "Additional grouping or summary expression");

    private (string Name, int Pool, int Index) ReadReference(CrystalRecordReader reader) =>
        (ReadString(reader), reader.ReadNarrow(), reader.ReadUInt16());

    private string ReadString(CrystalRecordReader reader, bool allowWhitespace = false) =>
        reader.ReadName(_limits.MaxTextCharacters, ref _remainingCharacters, allowWhitespace);

    private static bool ReadReportOptions(CrystalRecordReader record) => record.Remaining == 43
        ? record.Matches([0, 1, 2, 0, 0, 0, 1, 0, 1, 0, 2, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 1, 0, 1, 0,
            0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 1, 0, 0, 0, 0])
        : record.Matches([0, 1, 2, 0, 0, 0, 0, 0, 0, 0, 2, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 1, 0, 1, 0,
            0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 1, 0, 0, 0, 0, 0, 0]);

    private static void Require(bool accepted, string feature) {
        if (!accepted) throw Unsupported(feature);
    }

    private static ReportException Unsupported(string feature) =>
        new("CRYSTAL_DATA_UNSUPPORTED", "Contents", feature + " is outside the supported native record execution profile.");
}
