using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Rdl;

internal sealed partial class RdlReader {
    private static readonly ReportExpressionScope ConstantScope =
        new(new Dictionary<string, ReportDataset>(), null, Array.Empty<string>(), AllowField: false, AllowAggregate: false);

    private readonly HashSet<string> _usedParameters = new(StringComparer.Ordinal);
    private IReadOnlyDictionary<string, ReportParameter> _parameters = new Dictionary<string, ReportParameter>();

    private List<ReportParameter> ReadParameters() {
        var parameters = new List<ReportParameter>();
        if (Optional(_root, "ReportParameters") is not { } collection) return parameters;
        Only(collection, "ReportParameter");
        var names = new HashSet<string>(StringComparer.Ordinal);
        foreach (var element in collection.Elements(_ns + "ReportParameter")) {
            Only(element, "DataType", "Nullable", "DefaultValue", "AllowBlank", "Prompt", "Hidden", "ValidValues", "MultiValue", "UsedInQuery");
            string name = Name(element);
            if (!names.Add(name)) {
                throw Error(element, "RDL_DUPLICATE_NAME", $"The parameter '{name}' is defined more than once.");
            }
            var dataType = Required(element, "DataType");
            Type type = dataType.Value.Trim() switch {
                "String" => typeof(string),
                "Integer" => typeof(int),
                "Float" => typeof(double),
                "Boolean" => typeof(bool),
                "DateTime" => typeof(DateTime),
                _ => throw Error(dataType, "RDL_PARAMETER_TYPE", "Use String, Integer, Float, Boolean or DateTime.")
            };
            bool list = HasTrueValue(element, "MultiValue");
            string? prompt = Optional(element, "Prompt") is { } text && TryReadConstant(text, typeof(string), out object? label)
                ? label as string : null;
            var parameter = new ReportParameter(name, type, choices: ReadChoices(element, type), isOptional: HasTrueValue(element, "Nullable"),
                allowsMultipleValues: list) {
                Declaration = new ReportParameter.Source(prompt),
                RejectsEmptyText = type == typeof(string) && !HasTrueValue(element, "AllowBlank")
            };
            parameters.Add(ReadDefault(element, type, list) is { } value ? parameter.WithSavedValue(value, isFixed: false) : parameter);
        }
        return parameters;
    }

    // A parameter that only feeds the query or the prompt changes nothing here, because the application supplies the rows.
    private IReadOnlyList<ReportParameter> WithUnusedOptional(IEnumerable<ReportParameter> parameters) =>
        parameters.Select(item => item.AllowsNull || _usedParameters.Contains(item.Name) ? item : item.WithNullAllowed()).ToArray();

    // Choices that come from a query or a calculated expression are unknown, so the parameter then accepts any value.
    private List<ReportParameterChoice>? ReadChoices(XElement parameter, Type type) {
        if (Optional(parameter, "ValidValues") is not { } valid) return null;
        Only(valid, "ParameterValues", "DataSetReference");
        if (Optional(valid, "ParameterValues") is not { } values) return null;
        Only(values, "ParameterValue");
        var choices = new List<ReportParameterChoice>();
        foreach (var element in values.Elements(_ns + "ParameterValue")) {
            Only(element, "Value", "Label");
            if (Optional(element, "Value") is not { } source) continue;
            if (!TryReadConstant(source, type, out object? value)) return null;
            if (value is null) continue;
            string label = Optional(element, "Label") is { } text && TryReadConstant(text, typeof(string), out object? shown)
                ? shown as string ?? string.Empty : string.Empty;
            choices.Add(new ReportParameterChoice(value, label));
        }
        return choices;
    }

    // A default that needs a query or a calculation is left out, so the caller has to supply the value.
    private object? ReadDefault(XElement parameter, Type type, bool list) {
        if (Optional(parameter, "DefaultValue") is not { } defaults) return null;
        Only(defaults, "Values", "DataSetReference");
        if (Optional(defaults, "Values") is not { } values) return null;
        Only(values, "Value");
        var items = new List<object>();
        foreach (var element in values.Elements(_ns + "Value")) {
            if (!TryReadConstant(element, type, out object? value) || value is null) return null;
            items.Add(value);
        }
        return items.Count == 0 ? null : list ? items.ToArray() : items[0];
    }

    private static bool TryReadConstant(XElement element, Type type, out object? value) {
        value = element.Value;
        if (element.Value.StartsWith("=", StringComparison.Ordinal)) {
            try {
                if (ReadExpression(element.Value, ConstantScope, constant: false, (code, message) => Error(element, code, message))
                    is not RdlOperation { Kind: RdlOperator.Constant } constant) return false;
                value = constant.Value;
            } catch (ReportException) {
                return false;
            }
        }
        if (value is null || type.IsInstanceOfType(value)) return true;
        string text = Convert.ToString(value, CultureInfo.InvariantCulture)!;
        object? parsed = null;
        if (type == typeof(string)) parsed = text;
        else if (type == typeof(int) && int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out int whole)) parsed = whole;
        else if (type == typeof(double) && double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double number)) parsed = number;
        else if (type == typeof(bool) && bool.TryParse(text, out bool flag)) parsed = flag;
        else if (type == typeof(DateTime) && DateTime.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out var date)) parsed = date;
        value = parsed ?? throw Error(element, "RDL_PARAMETER_VALUE", "The value does not fit the parameter's data type.");
        return true;
    }
}
