# OfficeIMO JSON Benchmarks

This opt-in project compares OfficeIMO.Json with JsonSchema.Net 9.7.3, JsonPath.Net 3.2.1, JsonPatch.Net 5.1.1, Microsoft.AspNetCore.JsonPatch.SystemTextJson 10.0.16 and the JSONPath queries of Newtonsoft.Json 13.0.4, and its parser with System.Text.Json. OfficeIMO packages use none of them.

The JsonSchema.Net, JsonPath.Net and JsonPatch.Net packages have their own agreement (`OSMFEULA.txt`), which asks companies above a revenue threshold for a monthly fee, so read it before you restore this project. The project is not part of `OfficeIMO.slnx`, and building the solution never restores these packages.

```sh
dotnet run -c Release -f net10.0 --project ./Sources/OfficeIMO.Json.Benchmarks -- --validate-workloads
dotnet run -c Release -f net10.0 --project ./Sources/OfficeIMO.Json.Benchmarks -- --filter "*"
```

The input is a generated list of 1,000 records of about 145 KB, valid or with 20 wrong prices. The first command, and the setup of the schema benchmarks, check that all libraries give the same result: the valid list is accepted, the 20 errors are found, a query selects the same values in the same order, and a patch leads to the same list.

- `JsonParseBenchmarks`: read the text into a model. `JsonData` holds exact numbers and the line and column of every value, while `JsonDocument` indexes the text and decodes values when they are read.
- `JsonSchemaCheckBenchmarks`: answer whether the list is valid, with and without reading it first. JsonSchema.Net uses its `Flag` output.
- `JsonSchemaErrorBenchmarks`: count the 20 errors. JsonSchema.Net uses its `List` output, which also holds successful results, so only the errors at a price count.
- `JsonPathSelectBenchmarks`: count what four queries select from a model: fixed names, a filter, `..` and a slice. JsonPath.Net and OfficeIMO also keep where each value is. Newtonsoft.Json returns tokens that know their parents, and reads the query each time because it has no parsed form.
- `JsonPathLocationBenchmarks`: read 1,000 matches and write the normalized path of each.
- `JsonPathParseBenchmarks`: read a query with a filter.
- `JsonPatchApplyBenchmarks`: read the list, apply 120 operations, 20 of each kind, and write the result. `JsonNode`, which the other two use, copies the parts nobody touched from the text it read. Microsoft's library changes the model it gets, while the other two return a new one.
- `JsonPatchApplyToModelBenchmarks`: apply the same patch to a list read before, which stays as it is. Microsoft's library gets a copy.
- `JsonPatchParseBenchmarks`: read that patch.
- `JsonPatchCreateBenchmarks`: build the 40 operations between two lists. Microsoft's library has no function for it.
