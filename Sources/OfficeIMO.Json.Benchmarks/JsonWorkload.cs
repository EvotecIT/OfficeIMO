using System.Globalization;
using System.Text;
using System.Text.Json;
using Reference = Json.Schema;

namespace OfficeIMO.Json.Benchmarks;

/// <summary>A list of 1,000 records, valid or with 20 wrong prices, and the schema both libraries check it with.</summary>
internal static class JsonWorkload {
    internal const int InvalidRecords = 20;

    internal const string Schema = """
        {
          "$schema": "https://json-schema.org/draft/2020-12/schema",
          "type": "array",
          "items": {
            "type": "object",
            "required": ["id", "name", "email", "price"],
            "additionalProperties": false,
            "properties": {
              "id": { "type": "integer", "minimum": 1 },
              "name": { "type": "string", "minLength": 1, "maxLength": 80 },
              "email": { "type": "string", "pattern": "^[^@]+@[^@]+$" },
              "price": { "type": "number", "minimum": 0 },
              "tags": { "type": "array", "items": { "type": "string" }, "maxItems": 10 },
              "status": { "enum": ["new", "open", "closed"] },
              "address": { "$ref": "#/$defs/address" }
            }
          },
          "$defs": {
            "address": {
              "type": "object",
              "required": ["city"],
              "properties": { "city": { "type": "string" }, "zip": { "type": "string", "pattern": "^[0-9]{5}$" } }
            }
          }
        }
        """;

    internal static readonly string Valid = Create(wrongPrices: false);
    internal static readonly string Invalid = Create(wrongPrices: true);

    internal static readonly Reference.EvaluationOptions Flag = new() { OutputFormat = Reference.OutputFormat.Flag };
    internal static readonly Reference.EvaluationOptions List = new() { OutputFormat = Reference.OutputFormat.List };

    private static string Create(bool wrongPrices) {
        var text = new StringBuilder("[");
        for (int id = 1; id <= 1000; id++) {
            if (id > 1) text.Append(',');
            string price = wrongPrices && id % (1000 / InvalidRecords) == 0 ? "-1" : id.ToString(CultureInfo.InvariantCulture) + ".25";
            text.Append(CultureInfo.InvariantCulture, $$"""{"id":{{id}},"name":"Item {{id}}","email":"u{{id}}@example.com","price":{{price}},"tags":["a","b","c"],"status":"open","address":{"city":"Town","zip":"{{10000 + id}}"} }""");
        }
        return text.Append(']').ToString();
    }

    /// <summary>
    /// Counts the wrong prices. The list output holds a result for every schema evaluated, successful ones and the
    /// failed records and list around each error included.
    /// </summary>
    internal static int CountErrors(Reference.EvaluationResults results) {
        int count = 0;
        foreach (Reference.EvaluationResults detail in results.Details ?? []) {
            if (detail.Errors is { Count: > 0 } && detail.InstanceLocation.ToString().EndsWith("/price", StringComparison.Ordinal)) count++;
        }
        return count;
    }

    /// <summary>Throws unless both libraries give the expected answer for the valid and the invalid list.</summary>
    internal static void Validate() {
        JsonSchema schema = JsonSchema.Parse(Schema);
        Reference.JsonSchema reference = Reference.JsonSchema.FromText(Schema);
        using JsonDocument valid = JsonDocument.Parse(Valid), invalid = JsonDocument.Parse(Invalid);
        if (!schema.IsValid(JsonData.Parse(Valid)) || !reference.Evaluate(valid.RootElement, Flag).IsValid
            || schema.Validate(JsonData.Parse(Invalid)).Findings.Count != InvalidRecords
            || CountErrors(reference.Evaluate(invalid.RootElement, List)) != InvalidRecords) {
            throw new InvalidOperationException("The libraries do not give the expected result for the benchmark input.");
        }
    }
}
