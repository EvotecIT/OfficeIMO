using OfficeIMO.Json;

namespace OfficeIMO.Reporting.Serialization;

internal static partial class ReportLinkedDataSerializer {
    private static readonly JsonSchema LinkedDataSchema = JsonSchema.Parse("""
        {
          "type": "object",
          "required": ["format", "version", "kind", "parentParameters", "childDefinitions", "invocations"],
          "additionalProperties": false,
          "properties": {
            "format": { "const": "OfficeIMO.Reporting" },
            "version": { "const": 0 },
            "kind": { "const": "linkedData" },
            "parentParameters": { "$ref": "#/$defs/parameters" },
            "parentDataset": {
              "type": "object", "required": ["name", "fields"], "additionalProperties": false,
              "properties": { "name": { "$ref": "#/$defs/name" }, "fields": { "$ref": "#/$defs/fields" } }
            },
            "childDefinitions": {
              "type": "array", "minItems": 1, "maxItems": 4096,
              "items": { "$ref": "#/$defs/child" }
            },
            "invocations": {
              "type": "array", "minItems": 1, "maxItems": 4096,
              "items": { "$ref": "#/$defs/invocation" }
            }
          },
          "$defs": {
            "name": { "type": "string", "maxLength": 65534, "pattern": "\\S" },
            "parameters": {
              "type": "array", "maxItems": 4096, "items": {
                "type": "object",
                "required": ["name", "type", "min", "max", "maxLength", "choices"],
                "additionalProperties": false,
                "properties": {
                  "name": { "$ref": "#/$defs/name" },
                  "type": { "enum": ["string", "number"] },
                  "min": { "type": ["number", "null"] },
                  "max": { "type": ["number", "null"] },
                  "maxLength": { "type": ["integer", "null"], "minimum": 0, "maximum": 65534 },
                  "choices": {
                    "type": "array", "maxItems": 65535, "items": {
                      "type": "object", "required": ["value", "label"], "additionalProperties": false,
                      "properties": { "value": { "type": ["number", "string"], "maxLength": 65534 }, "label": { "type": "string", "maxLength": 65534 } }
                    }
                  }
                }
              }
            },
            "child": {
              "type": "object", "required": ["id", "name", "parameters", "dataset", "fields"], "additionalProperties": false,
              "properties": {
                "id": { "$ref": "#/$defs/name" },
                "name": { "$ref": "#/$defs/name" },
                "parameters": { "$ref": "#/$defs/parameters" },
                "dataset": { "$ref": "#/$defs/name" },
                "fields": { "$ref": "#/$defs/fields" }
              }
            },
            "fields": {
              "type": "array", "minItems": 1, "maxItems": 4096, "items": {
                "type": "object", "required": ["name", "column", "type"], "additionalProperties": false,
                "properties": {
                  "name": { "$ref": "#/$defs/name" },
                  "column": { "$ref": "#/$defs/name" },
                "type": { "enum": ["string", "number", "int16", "int32", "currency", "dateTime"] }
                }
              }
            },
            "invocation": {
              "type": "object",
              "required": ["child", "band", "section", "sectionOrdinal", "object", "links"],
              "additionalProperties": false,
              "if": { "properties": { "band": { "const": "PageHeader" } } },
              "then": { "not": { "required": ["suppressSource"] } },
              "else": { "required": ["suppressSource"] },
              "properties": {
                "child": { "$ref": "#/$defs/name" },
                "band": { "enum": ["PageHeader", "Detail", "ReportFooter"] },
                "section": { "$ref": "#/$defs/name" },
                "sectionOrdinal": { "type": "integer", "minimum": 0, "maximum": 2147483647 },
                "object": { "$ref": "#/$defs/name" },
                "suppressSource": { "$ref": "#/$defs/name" },
                "links": {
                  "type": "array", "minItems": 1, "maxItems": 4096, "items": {
                    "type": "object",
                    "required": ["childParameter", "sourceLanguage", "sourceText"],
                    "oneOf": [
                      { "required": ["parentParameter"] },
                      { "required": ["parentField"] },
                      { "required": ["formulaName", "formulaSource"] }
                    ],
                    "additionalProperties": false,
                    "properties": {
                      "parentParameter": { "$ref": "#/$defs/name" },
                      "parentField": { "$ref": "#/$defs/name" },
                      "formulaName": { "$ref": "#/$defs/name" },
                      "formulaSource": { "$ref": "#/$defs/name" },
                      "childParameter": { "$ref": "#/$defs/name" },
                      "sourceLanguage": { "const": "Crystal" },
                      "sourceText": { "$ref": "#/$defs/name" }
                    }
                  }
                }
              }
            }
          }
        }
        """, new JsonSchemaOptions { MaxErrors = 1, MaxDepth = 32 });
}
