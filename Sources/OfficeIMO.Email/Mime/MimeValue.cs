namespace OfficeIMO.Email;

internal sealed class MimeValue {
    private readonly Dictionary<string, string> _parameters = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

    internal MimeValue(string value) {
        Value = value;
    }

    internal string Value { get; }

    internal IDictionary<string, string> Parameters => _parameters;

    internal MimeValue WithValue(string value) {
        var result = new MimeValue(value);
        foreach (KeyValuePair<string, string> parameter in _parameters) result._parameters[parameter.Key] = parameter.Value;
        return result;
    }

    internal string? GetParameter(string name) {
        string value;
        return _parameters.TryGetValue(name, out value!) ? value : null;
    }
}
