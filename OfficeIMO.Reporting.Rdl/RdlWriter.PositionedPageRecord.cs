using System.Globalization;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Rdl;

internal sealed partial class RdlWriter {
    private const string InvariantCulture = "System.Globalization.CultureInfo.InvariantCulture";
    private const int MaxPackedPageRecordCharacters = RdlReport.MaxXmlCharacters;
    private const string PageRecordLimitMessage = "The Crystal page-record value exceeds its RDL length limit.";

    private sealed class PositionedPageRecord {
        internal string? Name { get; set; }
        internal Dictionary<string, (int Ordinal, bool IsText, string Encode, string Decode)> Columns { get; } = new(StringComparer.Ordinal);
    }

    private static string PageRecordAggregate(string textbox, PositionedScope scope) =>
        $"{(scope == PositionedScope.PageFirstRecord ? "First" : "Last")}(ReportItems!{textbox}.Value)";

    private static string BindPackedPageRecord(string formula, PositionedBinding binding, PositionedScope scope) {
        // A faulted task raises a named renderer error from a single-line expression without a custom code block.
        string oversized = "System.Threading.Tasks.Task.FromException(Of String())" +
            $"(New System.InvalidOperationException({VbString(PageRecordLimitMessage)})).GetAwaiter().GetResult()";
        string fields = $"If(System.Object.Equals(pageRecord, \"!\"), {oversized}, " +
            "If(IsNothing(pageRecord), CType(Nothing, String()), CStr(pageRecord).Split(\"|\"c)))";
        return $"(Function(pageRecord As Object) (Function(pageFields As String()) {formula})({fields}))" +
            $"({PageRecordAggregate(binding.PageRecord.Name!, scope)})";
    }

    private string ReadPackedPageField(PositionedBinding binding, string field, string location) {
        var record = binding.PageRecord;
        if (!record.Columns.TryGetValue(field, out var column)) {
            if (binding.Dataset.FieldTypes?.TryGetValue(field, out Type? type) != true || type is null) {
                throw UnsupportedPageRecordField(location, field);
            }
            var (encode, decode) = PackedPageConversion(type, location, field);
            column = (record.Columns.Count, type == typeof(string), encode, decode);
            record.Columns.Add(field, column);
            record.Name ??= AnonymousName("PageRecord");
        }
        string index = column.Ordinal.ToString(CultureInfo.InvariantCulture);
        return "If(IsNothing(pageFields), CType(Nothing, Object), " +
            $"(Function(cell As String) If(cell = \"-\", CType(Nothing, Object), CObj({column.Decode})))(pageFields({index})))";
    }

    private IEnumerable<(string Name, string Value)> WritePageRecordSources(PositionedBinding binding) {
        foreach (var field in binding.PageRecordFields) yield return (field.Value, FieldValue(binding, field.Key));
        if (binding.PageRecord.Name is not { } name) yield break;

        var columns = new List<string>(binding.PageRecord.Columns.Count);
        // Allow a marker, delimiter, and up to 32 invariant characters for every non-text value.
        string overhead = (34L * binding.PageRecord.Columns.Count).ToString(CultureInfo.InvariantCulture) + "L";
        var lengths = new List<string> { overhead };
        foreach (var column in binding.PageRecord.Columns.OrderBy(item => item.Value.Ordinal)) {
            _token.ThrowIfCancellationRequested();
            string field = FieldValue(binding, column.Key);
            columns.Add($"(Function(value As Object) If(IsNothing(value), \"-\", \"+\" & {column.Value.Encode}))(CObj({field}))");
            // A text code unit becomes at most three units after escaping. Len(Nothing) is zero.
            if (column.Value.IsText) lengths.Add($"3L * CLng(Len(CStr({field})))");
        }
        string limit = MaxPackedPageRecordCharacters.ToString(CultureInfo.InvariantCulture);
        string value = $"If({string.Join(" + ", lengths)} > {limit}L, \"!\", " +
            $"System.String.Join(\"|\", New String() {{{string.Join(", ", columns)}}}))";
        if (value.Length > MaxPositionedExpressionLength) {
            throw new ReportException("RDL_EXPORT_LIMIT", "Crystal page record", "The RDL page-record source exceeds the expression limit.");
        }
        _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_PAGE_RECORD_LIMIT", OfficeDiagnosticSeverity.Information,
            $"An RDL page record has a {limit}-code-unit budget. It counts every referenced field, including those in unselected formula branches, " +
            "at three code units per source text character plus field overhead. Oversized records raise expression errors.",
            "Crystal page record", lossKind: OfficeConversionLossKind.Omission));
        yield return (name, value);
    }

    private static (string Encode, string Decode) PackedPageConversion(Type type, string location, string field) {
        // The delimiter never occurs within a cell, and the leading marker separates Nothing from empty text.
        if (type == typeof(string)) return ("CStr(value).Replace(\"%\", \"%25\").Replace(\"|\", \"%7C\")",
            "cell.Substring(1).Replace(\"%7C\", \"|\").Replace(\"%25\", \"%\")");
        const string data = "cell.Substring(1)";
        if (type == typeof(short)) return ($"CShort(value).ToString({InvariantCulture})", $"System.Int16.Parse({data}, {InvariantCulture})");
        if (type == typeof(int)) return ($"CInt(value).ToString({InvariantCulture})", $"System.Int32.Parse({data}, {InvariantCulture})");
        if (type == typeof(decimal)) return ($"CDec(value).ToString({InvariantCulture})", $"System.Decimal.Parse({data}, {InvariantCulture})");
        if (type == typeof(double)) return ($"System.BitConverter.DoubleToInt64Bits(CDbl(value)).ToString({InvariantCulture})",
            $"System.BitConverter.Int64BitsToDouble(System.Int64.Parse({data}, {InvariantCulture}))");
        if (type == typeof(DateTime)) return ($"CDate(value).ToBinary().ToString({InvariantCulture})",
            $"System.DateTime.FromBinary(System.Int64.Parse({data}, {InvariantCulture}))");
        throw UnsupportedPageRecordField(location, field);
    }

    private static ReportException UnsupportedPageRecordField(string location, string field) =>
        new("RDL_EXPORT_CRYSTAL_EXPRESSION", location, $"The page-record field '{field}' has no qualified RDL representation.");
}
