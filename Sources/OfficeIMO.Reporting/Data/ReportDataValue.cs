using System.Globalization;
using System.Text;
using OfficeIMO.Json;

namespace OfficeIMO.Reporting.Data;

/// <summary>Supplies exact lexical values for both data output formats.</summary>
internal readonly record struct ReportDataValue(string Type, string? Text) {
    internal static readonly Encoding Utf8 = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false, throwOnInvalidBytes: true);
    private static readonly CultureInfo Culture = CultureInfo.InvariantCulture;
    private static readonly Dictionary<Type, string> Types = new() {
        [typeof(object)] = "object",
        [typeof(string)] = "string",
        [typeof(bool)] = "boolean",
        [typeof(DateTime)] = "dateTime",
        [typeof(decimal)] = "decimal",
        [typeof(double)] = "double",
        [typeof(float)] = "single",
        [typeof(byte)] = "uint8",
        [typeof(sbyte)] = "int8",
        [typeof(short)] = "int16",
        [typeof(ushort)] = "uint16",
        [typeof(int)] = "int32",
        [typeof(uint)] = "uint32",
        [typeof(long)] = "int64",
        [typeof(ulong)] = "uint64"
    };

    internal static string TypeOf(Type type) => Types.TryGetValue(type, out var name) ? name
        : throw new ReportException("REPORT_DATA_TYPE", type.Name, "The value type is outside the report data profile.");

    internal bool IsText => Type is "string" or "dateTime";

    internal static ReportDataValue From(object value) {
        if (value is DBNull) return new ReportDataValue("null", null);
        string type = TypeOf(value.GetType());
        string text = value switch {
            string s when JsonText.IsWellFormedUtf16(s) => s,
            DateTime date => date.ToString("O", Culture),
            bool boolean => boolean ? "true" : "false",
            double number when !double.IsNaN(number) && !double.IsInfinity(number) => FloatingText(number, "G17"),
            float number when !float.IsNaN(number) && !float.IsInfinity(number) => FloatingText(number, "G9"),
            IFormattable exact when value is not (double or float) => exact.ToString(null, Culture),
            _ => throw new ReportException("REPORT_DATA_VALUE", type, "The value cannot be represented in the report data profile.")
        };
        return new ReportDataValue(type, text);
    }

    private static string FloatingText(double value, string format) => value == 0 && BitConverter.DoubleToInt64Bits(value) < 0
        ? "-0" : value.ToString(format, Culture);
}
