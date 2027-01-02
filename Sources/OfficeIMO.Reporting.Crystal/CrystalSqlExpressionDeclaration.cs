using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

/// <summary>Recognizes native bindings without opening a connection or submitting SQL.</summary>
internal readonly record struct CrystalSqlExpressionDeclaration(string? ProjectedCurrency, CrystalStaticExpression? DayDifference) {
    internal const ushort Tag = 0x0081;

    internal static CrystalSqlExpressionDeclaration Read(CrystalRecordReader record, int characterLimit,
        ref int remainingCharacters, IReadOnlyList<CrystalDatabaseField>? dateFields = null) {
        var (metadata, name, source) = ReadHeader(record, characterLimit, ref remainingCharacters);
        return ReadBody(record, metadata, name, source, characterLimit, ref remainingCharacters, dateFields);
    }

    internal static (CrystalRecordReader Metadata, string Name, string Source) ReadHeader(CrystalRecordReader record,
        int characterLimit, ref int remainingCharacters) {
        var metadata = record.ReadRecord(0x0071, 0x0700);
        string name = metadata.ReadName(characterLimit, ref remainingCharacters);
        Require(name.Length != 0, "SQL expression name");
        string source = record.ReadName(characterLimit, ref remainingCharacters);
        return (metadata, name, source);
    }

    internal static CrystalSqlExpressionDeclaration ReadBody(CrystalRecordReader record, CrystalRecordReader metadata,
        string name, string source, int characterLimit, ref int remainingCharacters, IReadOnlyList<CrystalDatabaseField>? dateFields) {
        if (dateFields is not null && metadata.Remaining == 12 && metadata.PeekByte(0) == (byte)CrystalSavedFieldType.Int32) {
            Require(metadata.Matches([4, 0, 4, 0, 0, 0, 1, 0, 0, 0, 0, 4]) && ReadDateDependencyHeader(record),
                "Date difference declaration");
            string left = ReadDate(record, characterLimit, ref remainingCharacters, dateFields);
            string right = ReadDate(record, characterLimit, ref remainingCharacters, dateFields);
            Require(record.Remaining == 0 && source == $"({Quoted(left)} - {Quoted(right)})", "Date difference operands");

            // The two local Date columns and their declared order own the calculation.
            // Neither the database dialect nor the expression text participates at run time.
            return new(null, new CrystalStaticExpression("%" + name, scope => {
                scope.SpendWork(1);
                return scope.CurrentRecordField(left) is DateTime last && scope.CurrentRecordField(right) is DateTime first
                    ? (last.Date - first.Date).Days : null;
            }, definition: new ReportExpressionDefinition.DateDayDifference(
                new ReportExpressionDefinition.FormulaField(left, CalendarDay: true),
                new ReportExpressionDefinition.FormulaField(right, CalendarDay: true))));
        }

        Require(record.Matches([0, 0, 0, 0]), "SQL expression dependencies");
        if (source.Length == 0) {
            Require(metadata.Matches([11, 0, 255, 0, 0, 0, 1, 0, 0, 1, 255, 254]), "Empty SQL expression metadata");
            return new();
        }

        Require(metadata.Matches([7, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8]), "SQL expression type metadata");
        int tableEnd = source.IndexOf('`', 1);
        int columnStart = tableEnd + 3;
        int last = source.Length - 1;
        Require(source[0] == '`' && tableEnd > 1 && columnStart < last && source[tableEnd + 1] == '.' && source[tableEnd + 2] == '`'
            && source.IndexOf('`', columnStart) == last && source.IndexOf('.', 1, tableEnd - 1) < 0
            && source.IndexOf('.', columnStart, last - columnStart) < 0, "SQL expression projection");
        return new(source.Substring(1, tableEnd - 1) + "." + source.Substring(columnStart, last - columnStart), null);
    }

    internal static bool ReadDateDependencyHeader(CrystalRecordReader record) => record.Consume([0, 1, 0, 2]);

    private static string Quoted(string field) => "\"" + field.Replace(".", "\".\"") + "\"";

    private static string ReadDate(CrystalRecordReader record, int characterLimit, ref int remainingCharacters,
        IReadOnlyList<CrystalDatabaseField> fields) {
        string name = record.ReadName(characterLimit, ref remainingCharacters);
        int pool = record.ReadNarrow();
        int index = record.ReadUInt16();
        int dot = name.IndexOf('.');
        Require(pool == 0 && index < fields.Count && fields[index].Name == name && fields[index].Type == CrystalSavedFieldType.Date
            && dot > 0 && dot < name.Length - 1 && dot == name.LastIndexOf('.') && name.IndexOf('"') < 0, "Date difference field");
        return name;
    }

    private static void Require(bool accepted, string feature) {
        if (!accepted) throw new NotSupportedException($"{feature} is outside the supported native record execution profile.");
    }
}
