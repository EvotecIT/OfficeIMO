# YAML, TOML and data conversion

Open work for YAML, TOML and conversions between structured data formats. The [YAML package](../../Sources/OfficeIMO.Yaml/README.md), the [TOML design](../officeimo.toml-engine-design.md) and the [conversion design](../officeimo.data-conversions-design.md) describe current behavior.

## Benchmarks

- **Data conversions**: Measure conversions between JSON, JSON Lines, YAML, TOML, XML, CSV, TSV and worksheets on Windows and Linux as well as macOS.
- **YAML**: Run the full YAML library comparison on Windows, Linux and macOS and publish it. The [YAML benchmarks](https://officeimo.com/benchmarks/yaml/) show standard runs for Windows and macOS.
- **TOML**: Run the full comparison with Tomlyn 2.11.1, Tomlet and CsToml on Windows, Linux and macOS, publish it, and replace the dated [performance tables](../officeimo.toml-engine-design.md#performance) with a link to the [TOML benchmarks](https://officeimo.com/benchmarks/toml/).
