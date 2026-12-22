using OfficeIMO.Toml.Benchmarks;

// Kept outside the OfficeIMO.Toml namespaces, whose types have the same names as the ones the generated code uses.
namespace MeziantouReference;

[global::Meziantou.Framework.Toml.Serialization.TomlSourceGenerationOptions(PropertyNamingPolicy = global::Meziantou.Framework.Toml.TomlKnownNamingPolicy.KebabCaseLower)]
[global::Meziantou.Framework.Toml.Serialization.TomlSerializable(typeof(PyProject))]
[global::Meziantou.Framework.Toml.Serialization.TomlSerializable(typeof(CargoWorkspaceManifest))]
[global::Meziantou.Framework.Toml.Serialization.TomlSerializable(typeof(UvLock))]
public sealed partial class MeziantouBenchmarkContext : global::Meziantou.Framework.Toml.Serialization.TomlSerializerContext {
}
