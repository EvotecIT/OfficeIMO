using System.Diagnostics.CodeAnalysis;

namespace OfficeIMO.Reporting.Crystal;

/// <summary>A qualified, typed binding from the native field definition.</summary>
internal class CrystalDatabaseField {
    internal CrystalDatabaseField(string name, CrystalSavedFieldType type, bool isSingleCharacter = false) =>
        (Name, Type, IsSingleCharacter) = (name, type, isSingleCharacter);

    internal string Name { get; }
    internal CrystalSavedFieldType Type { get; }
    internal bool IsSingleCharacter { get; }
#if NET8_0_OR_GREATER
    [DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicFields | DynamicallyAccessedMemberTypes.PublicProperties)]
#endif
    internal Type ClrType => Type switch {
        CrystalSavedFieldType.Int16 => typeof(short),
        CrystalSavedFieldType.Int32 => typeof(int),
        CrystalSavedFieldType.Number => typeof(double),
        CrystalSavedFieldType.Currency => typeof(decimal),
        CrystalSavedFieldType.String or CrystalSavedFieldType.Memo => typeof(string),
        CrystalSavedFieldType.DateTime => typeof(DateTime),
        _ => throw new NotSupportedException($"Crystal database field type {(int)Type} is unsupported.")
    };

    internal static IReadOnlyList<CrystalDatabaseField> ReadDeclarations(byte[] definition, OfficeLegacyImportLimits limits,
        CancellationToken token) {
        var fields = new List<CrystalDatabaseField>();
        var records = new CrystalRecordReader(definition);
        int remainingCharacters = limits.MaxTextCharacters;
        while (records.Remaining != 0) {
            token.ThrowIfCancellationRequested();
            var record = records.ReadRecord(out ushort tag, out ushort? schema);
            if (tag != 0x0073) continue;
            if (schema != 0x0700) throw new NotSupportedException("The Crystal database field schema is unsupported.");
            var field = record.ReadRecord(0x0072, 0x0700).ReadRecord(0x0071, 0x0700);
            string name = field.ReadName(limits.MaxTextCharacters, ref remainingCharacters);
            var type = (CrystalSavedFieldType)field.ReadNarrow();
            // String capacities include the terminator and have a matching UTF-16 byte width.
            bool singleCharacter = type == CrystalSavedFieldType.String && field.Matches([0, 2, 0, 0, 0, 1, 0, 0, 0, 0, 4]);
            fields.Add(new CrystalDatabaseField(name, type, singleCharacter));
        }
        return fields;
    }

    internal static IReadOnlyList<CrystalDatabaseField> ReadPushedFields(byte[] definition, OfficeLegacyImportLimits limits,
        CancellationToken token) {
        var declared = ReadDeclarations(definition, limits, token);
        var names = new string?[declared.Count];
        var records = new CrystalRecordReader(definition);
        int remainingCharacters = limits.MaxTextCharacters;
        while (records.Remaining != 0) {
            token.ThrowIfCancellationRequested();
            var record = records.ReadRecord(out ushort tag, out ushort? schema);
            switch (tag) {
                case 0x0029 when schema == 0x0701:
                    ReadBinding(record);
                    break;
                case 0x009f:
                    if (schema != 0x0700) throw FieldBindingUnsupported();
                    record.ReadRecord(0x009e, 0x0700);
                    if (!record.TryReadFieldObjectReference(limits.MaxTextCharacters, ref remainingCharacters, out var field,
                        out int highlightCount) || highlightCount > 2) {
                        throw FieldBindingUnsupported();
                    }
                    Bind(field.Name, field.Pool, field.Index);
                    break;
                case 0x0077 when schema == 0x0700:
                    var formula = record.ReadRecord(0x0076, 0x0700);
                    formula.ReadRecord(0x0071, 0x0700);
                    int count = formula.ReadUInt16();
                    if (count > CrystalReportProgram.MaximumFormulaReferences) throw FieldBindingUnsupported();
                    for (int i = 0; i < count; i++) ReadBinding(formula);
                    break;
                case 0x007f when schema == 0x0700:
                    var summary = record.ReadRecord(0x007e, 0x0700);
                    summary.ReadRecord(0x0071, 0x0700);
                    summary.Skip(4); // Summary operation fields are validated by CrystalReportProgram.
                    ReadBinding(summary);
                    break;
                case CrystalCrossTabRecords.OpeningTag when schema == 0x0700:
                    CrystalCrossTabRecords.ReadBody(records, token);
                    break;
            }
        }
        if (names.Length == 0 || names.Any(name => name is null)
            || names.Distinct(StringComparer.Ordinal).Count() != names.Length) throw FieldBindingUnsupported();
        return declared.Select((field, index) => new CrystalDatabaseField(names[index]!, field.Type, field.IsSingleCharacter)).ToArray();

        void ReadBinding(CrystalRecordReader record) {
            string name = record.ReadName(limits.MaxTextCharacters, ref remainingCharacters);
            Bind(name, record.ReadNarrow(), record.ReadUInt16());
        }

        void Bind(string name, int pool, int index) {
            if (pool != 0) return;
            if ((uint)index >= (uint)declared.Count || declared[index].Name.Length == 0
                || !name.EndsWith("." + declared[index].Name, StringComparison.Ordinal)
                || (names[index] is { } known && known != name)) throw FieldBindingUnsupported();
            names[index] = name;
        }
    }

    private static ReportException FieldBindingUnsupported() => new("CRYSTAL_DATA_UNSUPPORTED", "Contents",
        "Application binding requires one consistent qualified reference for each declared database field.");
}
