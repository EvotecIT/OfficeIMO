namespace OfficeIMO.Yaml;

// Written by hand so Value(bool) gets no argumentless form: beside Value(string), Value(long) and Value(double), a bare
// Value() would read as setting the scalar to true.
public static partial class YamlScalarFluent {
    /// <summary>Sets a boolean value, keeping the source text when it already equals it (<c>TRUE</c>, or <c>yes</c> under YAML 1.1).</summary>
    /// <param name="yamlScalar">The instance.</param>
    /// <param name="value">The value.</param>
    /// <returns>The same instance.</returns>
    public static YamlScalar Value(this YamlScalar yamlScalar, bool value) {
        if (yamlScalar is null) throw new ArgumentNullException(nameof(yamlScalar));
        return yamlScalar.SetValue(value);
    }
}
