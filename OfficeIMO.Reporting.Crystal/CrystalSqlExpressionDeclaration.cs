namespace OfficeIMO.Reporting.Crystal;

/// <summary>Reads the qualified inert SQL-expression declaration shapes without interpreting SQL.</summary>
internal static class CrystalSqlExpressionDeclaration {
    internal const ushort Tag = 0x0081;

    internal static string? ReadProjection(CrystalRecordReader record, int characterLimit, ref int remainingCharacters) {
        var metadata = record.ReadRecord(0x0071, 0x0700);
        Require(metadata.ReadName(characterLimit, ref remainingCharacters).Length != 0, "SQL expression name");
        string source = record.ReadName(characterLimit, ref remainingCharacters);
        Require(record.Matches([0, 0, 0, 0]), "SQL expression dependencies");
        if (source.Length == 0) {
            Require(metadata.Matches([11, 0, 255, 0, 0, 0, 1, 0, 0, 1, 255, 254]), "Empty SQL expression metadata");
            return null;
        }

        Require(metadata.Matches([7, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8]), "SQL expression type metadata");
        int tableEnd = source.IndexOf('`', 1);
        int columnStart = tableEnd + 3;
        int last = source.Length - 1;
        Require(source[0] == '`' && tableEnd > 1 && columnStart < last && source[tableEnd + 1] == '.' && source[tableEnd + 2] == '`'
            && source.IndexOf('`', columnStart) == last && source.IndexOf('.', 1, tableEnd - 1) < 0
            && source.IndexOf('.', columnStart, last - columnStart) < 0, "SQL expression projection");
        return source.Substring(1, tableEnd - 1) + "." + source.Substring(columnStart, last - columnStart);
    }

    private static void Require(bool accepted, string feature) {
        if (!accepted) throw new NotSupportedException($"{feature} is outside the supported native record execution profile.");
    }
}
