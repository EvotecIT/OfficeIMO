# OfficeIMO.Json

Validate, query and patch JSON on .NET: JSON Schema, JSONPath, JSON Pointer, JSON Patch and JSON Merge Patch over one small data model. The package has no runtime dependencies beyond the .NET libraries (`System.Buffers` and `System.Memory` on the older targets), works with trimming and NativeAOT, and targets .NET Standard 2.0, .NET Framework 4.7.2 and .NET 10.

[OfficeIMO.Yaml](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Yaml/README.md) and [OfficeIMO.Toml](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Toml/README.md) use it too: `ToJsonData()` on a YAML or TOML document gives the same data model, so everything here also works on those files, with the line and column of the original text.

## Install

```sh
dotnet add package OfficeIMO.Json
```

## Reading JSON

```csharp
using OfficeIMO.Json;

JsonData data = JsonData.Parse(File.ReadAllText("settings.json"));
string? host = JsonPointer.Find(data, "/server/host")?.GetString();
```

`JsonData` is an immutable value: null, a boolean, a number, a string, an array or an object. Numbers keep their exact decimal value at any precision, and every value knows its `Line` and `Column`. `CreateObject`, `CreateArray`, `CreateString` and the other `Create` methods build values in code, `JsonData.DeepEquals` compares two of them, and `ToString()` writes compact JSON.

### Comments and JSON5

`JsonData.Parse(text)` accepts strict JSON (RFC 8259) only. Name another syntax to read configuration files written by hand:

```csharp
JsonData tsconfig = JsonData.Parse(File.ReadAllText("tsconfig.json"), JsonSyntax.Comments);
JsonData settings = JsonData.Parse("{ port: 0x1F90, hosts: ['a', 'b',], } // JSON5", JsonSyntax.Json5);
// {"port":8080,"hosts":["a","b"]}
```

- `JsonSyntax.Comments` (JSONC, `.jsonc` files) adds `//` and `/* */` comments and a trailing comma in objects and arrays.
- `JsonSyntax.Json5` (`.json5` files) reads [JSON5 1.0.0](https://spec.json5.org), except for `Infinity` and `NaN`. JSON has no value for them, so they are refused with their line and column.

Comments are dropped: the result is the same data that strict JSON gives, and `ToString()` writes strict JSON. `Line` and `Column` still point to the original text.

## Validating with JSON Schema

```csharp
JsonSchema schema = JsonSchema.Parse("""{ "type": "object", "required": ["name"], "properties": { "port": { "type": "integer", "maximum": 65535 } } }""");
JsonSchemaValidationResult result = schema.Validate(JsonData.Parse("""{ "port": 70000 }"""));
foreach (JsonSchemaFinding finding in result.Findings) Console.WriteLine(finding);
// 1:1 (root): Required property 'name' is missing.
// 1:11 /port: Value must be at most 65535.
```

Drafts 2020-12, 2019-09, 7 and 4 are supported, and draft 6 schemas are read with draft 7 rules. `IsValid` answers yes or no and stops at the first problem. `JsonSchemaOptions.FormatChecker` adds your own `format` values:

```csharp
var options = new JsonSchemaOptions {
    FormatChecker = (format, text) => format == "ticket" ? text.StartsWith("T-", StringComparison.Ordinal) : null
};
```

A value that matches no schema in `anyOf` or `oneOf` is one finding. Set `JsonSchemaOptions.ReportAlternatives` to also list why each alternative failed; `SchemaPath` tells them apart, such as `/properties/port/anyOf/0/type`.

References outside the schema resolve only through `JsonSchemaOptions.ReferenceResolver`; nothing is downloaded. [JSON Schema validation](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.json-schema-design.md) lists the keywords, formats and limits.

## Querying with JSONPath

```csharp
JsonData store = JsonData.Parse("""{ "book": [ { "title": "Moby Dick", "price": 8.99 }, { "title": "Sword of Honour", "price": 12.99 } ] }""");
foreach (JsonPathMatch match in JsonPath.Parse("$.book[?@.price < 10].title").Select(store)) {
    Console.WriteLine(match.Path + " = " + match.Value);
}
// $['book'][0]['title'] = "Moby Dick"
```

Queries follow RFC 9535: names, wildcards, indexes, slices, recursive descent, filters, and the functions `length`, `count`, `match`, `search` and `value`. A `JsonPath` is read once and can run many times, also from several threads. Each match has its value, its normalized `Path` and its JSON `Pointer`.

## Changing documents with patches

JSON Patch follows RFC 6902, JSON Merge Patch RFC 7396 and JSON Pointer RFC 6901.

```csharp
JsonPatch patch = JsonPatch.Parse("""[ { "op": "replace", "path": "/version", "value": 2 }, { "op": "add", "path": "/tags/-", "value": "new" } ]""");
JsonData changed = patch.Apply(JsonData.Parse("""{ "version": 1, "tags": [] }"""));
// {"version":2,"tags":["new"]}

JsonPatch difference = JsonPatch.Create(before, after);           // the operations that turn one document into another
JsonData merged = JsonMergePatch.Apply(settings, overrides);      // null removes a member, objects merge
```

A patch applies completely or not at all: `JsonPatchException` names the operation that failed, and the original value never changes. To patch a YAML or TOML file and keep its comments and layout, use `ApplyJsonPatch` and `ApplyMergePatch` on `YamlDocument` or `TomlDocument`.

## Untrusted input

| Input | Limit |
|---|---|
| JSON text | 512 nested levels in every syntax; 1,024 digits in a JSON5 hexadecimal number |
| Schemas | `MaxErrors`, `MaxDepth`, `MaxEvaluationSteps` and `RegexTimeout` in `JsonSchemaOptions` |
| JSONPath queries | 128 nested expressions, 10,000,000 steps in one run and one second for each regular expression match |
| JSON Patch | 1,024 parts in a pointer and 10,000,000 copied values in one patch; `JsonPatch.Create` replaces the whole document when it would need more than 10,000,000 steps |

## Related packages

- `OfficeIMO.Yaml` and `OfficeIMO.Toml` read, edit and write those formats, and validate them against JSON Schema.
- `OfficeIMO.Data.Conversions` converts between JSON, YAML, CSV, TOML and tables.
- `OfficeIMO.Reader.Json` reads JSON files as documents for search and extraction.
