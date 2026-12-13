using OfficeIMO.Json;

namespace OfficeIMO.Reporting.Serialization;

internal static partial class ReportDefinitionSerializer {
    // Recursive item choices and references take several validation steps per layout level.
    private static readonly JsonSchema DefinitionSchema = JsonSchema.Parse("""
        {
          "type": "object",
          "required": ["format", "version", "kind", "profile", "culture", "datasets", "sections"],
          "additionalProperties": false,
          "properties": {
            "format": { "const": "OfficeIMO.Reporting" },
            "version": { "const": 0 },
            "kind": { "const": "definition" },
            "profile": { "$ref": "#/$defs/name" },
            "culture": { "type": "string" },
            "metadata": {
              "type": ["object", "null"], "additionalProperties": false,
              "required": ["author", "description", "externalDataBinding"],
              "properties": {
                "author": { "type": ["string", "null"] },
                "description": { "type": ["string", "null"] },
                "externalDataBinding": { "type": "boolean" }
              }
            },
            "datasets": { "type": "array", "items": { "$ref": "#/$defs/dataset" } },
            "sections": { "type": "array", "minItems": 1, "items": { "$ref": "#/$defs/section" } }
          },
          "$defs": {
            "length": { "type": "number", "minimum": 0, "maximum": 7200000 },
            "positiveLength": { "type": "number", "exclusiveMinimum": 0, "maximum": 7200000 },
            "name": { "type": "string", "minLength": 1 },
            "dataset": {
              "type": "object", "required": ["name", "fields"], "additionalProperties": false,
              "properties": {
                "name": { "$ref": "#/$defs/name" },
                "fields": {
                  "type": "array",
                  "items": {
                    "type": "object", "required": ["name", "column"], "additionalProperties": false,
                    "properties": { "name": { "$ref": "#/$defs/name" }, "column": { "type": "string" } }
                  }
                }
              }
            },
            "section": {
              "type": "object", "additionalProperties": false,
              "required": ["width", "height", "leftMargin", "rightMargin", "topMargin", "bottomMargin", "bodyHeight", "items"],
              "properties": {
                "width": { "$ref": "#/$defs/positiveLength" },
                "height": { "$ref": "#/$defs/positiveLength" },
                "leftMargin": { "$ref": "#/$defs/length" },
                "rightMargin": { "$ref": "#/$defs/length" },
                "topMargin": { "$ref": "#/$defs/length" },
                "bottomMargin": { "$ref": "#/$defs/length" },
                "bodyHeight": { "$ref": "#/$defs/length" },
                "bodyWidth": { "anyOf": [{ "type": "null" }, { "$ref": "#/$defs/length" }] },
                "consumeContainerWhitespace": { "type": "boolean" },
                "items": { "type": "array", "items": { "$ref": "#/$defs/item" } }
              }
            },
            "item": { "oneOf": [{ "$ref": "#/$defs/text" }, { "$ref": "#/$defs/table" }] },
            "rectangle": {
              "type": "object", "required": ["left", "top", "width", "height"], "additionalProperties": false,
              "properties": {
                "left": { "$ref": "#/$defs/length" },
                "top": { "$ref": "#/$defs/length" },
                "width": { "$ref": "#/$defs/length" },
                "height": { "$ref": "#/$defs/length" }
              }
            },
            "expression": {
              "type": "object", "required": ["language", "source"], "additionalProperties": false,
              "properties": {
                "language": { "$ref": "#/$defs/name" }, "source": { "type": "string" },
                "constant": { "type": "boolean" }
              }
            },
            "text": {
              "type": "object", "required": ["kind", "rectangle", "name", "fontSize", "alignment", "runs"],
              "additionalProperties": false,
              "properties": {
                "kind": { "const": "text" },
                "rectangle": { "$ref": "#/$defs/rectangle" },
                "name": { "type": ["string", "null"] },
                "fontSize": { "$ref": "#/$defs/length" },
                "canGrow": { "type": "boolean" },
                "alignment": { "enum": ["Left", "Right", "NumericRight", "Center"] },
                "runs": { "type": "array", "items": { "$ref": "#/$defs/expression" } }
              }
            },
            "table": {
              "type": "object", "required": ["kind", "rectangle", "name", "dataset", "columns", "members", "rows"],
              "additionalProperties": false,
              "properties": {
                "kind": { "const": "table" },
                "rectangle": { "$ref": "#/$defs/rectangle" },
                "name": { "$ref": "#/$defs/name" },
                "dataset": { "type": ["string", "null"] },
                "columns": { "type": "array", "minItems": 1, "items": { "$ref": "#/$defs/positiveLength" } },
                "members": { "type": "array", "minItems": 1, "items": { "$ref": "#/$defs/member" } },
                "rows": { "type": "array", "minItems": 1, "items": { "$ref": "#/$defs/row" } }
              }
            },
            "member": {
              "type": "object", "required": ["name", "key", "children"], "additionalProperties": false,
              "properties": {
                "name": { "type": ["string", "null"], "minLength": 1 },
                "key": { "anyOf": [{ "type": "null" }, { "$ref": "#/$defs/expression" }] },
                "keepTogether": { "type": "boolean" },
                "sort": { "anyOf": [{ "type": "null" }, {
                  "type": "object", "required": ["value", "descending"], "additionalProperties": false,
                  "properties": { "value": { "$ref": "#/$defs/expression" }, "descending": { "type": "boolean" } }
                }] },
                "children": { "type": "array", "items": { "$ref": "#/$defs/member" } }
              }
            },
            "row": {
              "type": "object", "required": ["height", "cells"], "additionalProperties": false,
              "properties": {
                "height": { "$ref": "#/$defs/positiveLength" },
                "cells": { "type": "array", "minItems": 1, "items": { "$ref": "#/$defs/item" } }
              }
            }
          }
        }
        """, new JsonSchemaOptions { MaxErrors = 1, MaxDepth = 192 });
}
