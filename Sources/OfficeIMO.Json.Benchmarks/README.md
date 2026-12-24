# OfficeIMO JSON Benchmarks

This opt-in project compares OfficeIMO.Json with JsonSchema.Net 9.7.3, and its parser with System.Text.Json. JsonSchema.Net is referenced here only.

The JsonSchema.Net package has its own agreement (`OSMFEULA.txt`), which asks companies above a revenue threshold for a monthly fee, so read it before you restore this project. The project is not part of `OfficeIMO.slnx`, and building the solution never restores that package.

```sh
dotnet run -c Release -f net10.0 --project ./Sources/OfficeIMO.Json.Benchmarks -- --validate-workloads
dotnet run -c Release -f net10.0 --project ./Sources/OfficeIMO.Json.Benchmarks -- --filter "*"
```

The input is a generated list of 1,000 records of about 145 KB, valid or with 20 wrong prices. The first command, and the setup of the schema benchmarks, check that both libraries accept the valid list and find the 20 errors.

- `JsonParseBenchmarks`: read the text into a model. `JsonData` holds exact numbers and the line and column of every value, while `JsonDocument` indexes the text and decodes values when they are read.
- `JsonSchemaCheckBenchmarks`: answer whether the list is valid, with and without reading it first. JsonSchema.Net uses its `Flag` output.
- `JsonSchemaErrorBenchmarks`: count the 20 errors. JsonSchema.Net uses its `List` output, which also holds successful results, so only the errors at a price count.
