using System.Text;
using OfficeIMO.Json;
using OfficeIMO.Yaml;
using Xunit;

namespace OfficeIMO.Json.Tests;

// Validator contracts the official suite does not reach: exact numbers at extreme exponents, shared subtrees,
// ECMA-262 regex semantics .NET differs on, relative base URIs, and bounded work for hostile schemas and values.
public class JsonSchemaEdgeCaseTests {
    [Fact]
    public void ItemsAndPropertiesCannotBeChangedThroughACast() {
        JsonData data = JsonData.Parse("{\"a\":[1]}");

        Assert.False(data.Properties is KeyValuePair<string, JsonData>[]);
        Assert.False(data.Properties[0].Value.Items is JsonData[]);
    }

    [Fact]
    public void NumbersStayExactAtExtremeExponents() {
        Assert.False(JsonData.DeepEquals(JsonData.Parse("1e400"), JsonData.CreateNumber(double.PositiveInfinity)));
        Assert.Throws<FormatException>(() => JsonData.Parse("1e1000000000"));

        Assert.True(JsonSchema.Parse("{\"multipleOf\":1}").IsValid(JsonData.Parse("1e10001")));
        Assert.False(JsonSchema.Parse("{\"multipleOf\":1}").IsValid(JsonData.Parse("1e-10001")));
        JsonSchema tiny = JsonSchema.Parse("{\"multipleOf\":1e-400}");
        Assert.True(tiny.IsValid(JsonData.Parse("2e-400")));
        Assert.False(tiny.IsValid(JsonData.Parse("1.5e-400")));
    }

    // With time that grows with the square of the length, one of these numbers takes minutes to read.
    [Fact]
    public void NumbersWithMillionsOfDigitsReadWriteAndCompareExactly() {
        string digits = new string('7', 3_000_000);
        JsonData number = JsonData.Parse(digits);

        Assert.Equal(digits, number.ToString());
        Assert.Equal(digits, YamlDocument.Parse("a: " + digits).ToJsonData().Properties[0].Value.ToString());
        Assert.False(JsonData.DeepEquals(number, JsonData.Parse(digits.Substring(1) + "8")));
        Assert.True(JsonSchema.Parse("{\"multipleOf\":7}").IsValid(number));
        Assert.False(JsonSchema.Parse("{\"multipleOf\":2}").IsValid(number));
        Assert.False(JsonSchema.Parse("{\"maximum\":" + digits.Substring(1) + "}").IsValid(number));
    }

    [Theory]
    [InlineData("12", "1.2e1", 0)]
    [InlineData("0012.500", "12.5", 0)]
    [InlineData("-0.0", "0", 0)]
    [InlineData("0.12", "0.123", -1)]
    [InlineData("-0.12", "-0.123", 1)]
    [InlineData("100", "99.99", 1)]
    [InlineData("-100", "-99.99", -1)]
    [InlineData("-1", "1", -1)]
    public void ExactNumbersCompareByValue(string left, string right, int expected) {
        JsonData a = JsonData.ParseNumber(left), b = JsonData.ParseNumber(right);
        Assert.Equal(expected == 0, JsonData.DeepEquals(a, b));
        Assert.Equal(expected >= 0, JsonSchema.Parse("{\"minimum\":" + b + "}").IsValid(a));
        Assert.Equal(expected <= 0, JsonSchema.Parse("{\"maximum\":" + b + "}").IsValid(a));
    }

    [Fact]
    public void SharedSubtreesCompareHashAndPreviewInLinearTime() {
        JsonData x = JsonData.CreateNumber(1);
        JsonData y = JsonData.CreateNumber(1);
        for (int i = 0; i < 40; i++) {
            x = JsonData.CreateArray(new[] { x, x });
            y = JsonData.CreateArray(new[] { y, y });
        }

        Assert.True(JsonData.DeepEquals(x, y));
        Assert.False(JsonSchema.Parse("{\"uniqueItems\":true}").IsValid(JsonData.CreateArray(new[] { x, JsonData.CreateNumber(0), y })));
        JsonSchema schema = JsonSchema.From(JsonData.CreateObject(new[] { new KeyValuePair<string, JsonData>("const", x) }));
        JsonSchemaFinding finding = Assert.Single(schema.Validate(JsonData.CreateNumber(0)).Findings);
        Assert.True(finding.Message.Length < 200, finding.Message);
    }

    [Fact]
    public void PreviewsOfLongStringsAndNamesStayShort() {
        string huge = new string('x', 1_000_000);
        JsonData[] constants = {
            JsonData.CreateString(huge),
            JsonData.CreateObject(new[] { new KeyValuePair<string, JsonData>(huge, JsonData.CreateNull()) })
        };

        foreach (JsonData constant in constants) {
            JsonSchema schema = JsonSchema.From(JsonData.CreateObject(new[] { new KeyValuePair<string, JsonData>("const", constant) }));
            JsonSchemaFinding finding = Assert.Single(schema.Validate(JsonData.CreateNumber(0)).Findings);
            Assert.True(finding.Message.Length < 200, finding.Message.Length.ToString(System.Globalization.CultureInfo.InvariantCulture));
        }
    }

    [Theory]
    [InlineData("^..$", "\U0001F600", false)]
    [InlineData("^.$", "\U0001F600", true)]
    [InlineData("(?s:^.$)", "\n", true)]
    [InlineData("^.$", "\n", false)]
    [InlineData("(?m:^a$)", "a\nb", true)]
    [InlineData("^a$", "a\n", false)]
    [InlineData("^\\w+\\b", "aé", true)]
    [InlineData("^(?<a>a)(b)\\1$", "aba", true)]
    [InlineData("^(?<a>a)(b)\\1$", "abb", false)]
    [InlineData("^(?<a>a)(b)\\k<a>$", "aba", true)]
    [InlineData("^(?:(?<x>a)|(?<x>b))(c)\\2$", "bcb", true)]
    [InlineData("^(?:(?<x>a)|(?<x>b))\\k<x>$", "bb", true)]
    [InlineData("^(?:(?<x>a)|(?<x>b))\\k<x>$", "ba", false)]
    [InlineData("^(a)?\\1b$", "b", true)]
    public void PatternsFollowEcmaScriptSemantics(string pattern, string value, bool valid) {
        JsonSchema schema = JsonSchema.From(JsonData.CreateObject(new[] { new KeyValuePair<string, JsonData>("pattern", JsonData.CreateString(pattern)) }));

        Assert.Equal(valid, schema.IsValid(JsonData.CreateString(value)));
    }

    [Fact]
    public void AlternativesAreReportedOnRequest() {
        const string schema = """
            { "properties": { "port": { "anyOf": [ { "type": "integer" }, { "oneOf": [ { "const": "auto" }, { "type": "string", "pattern": "^[0-9]+$" } ] } ] } } }
            """;
        JsonData value = JsonData.Parse("{ \"port\": \"x\" }");

        Assert.Equal("anyOf", Assert.Single(JsonSchema.Parse(schema).Validate(value).Findings).Keyword);
        JsonSchemaValidationResult result = JsonSchema.Parse(schema, new JsonSchemaOptions { ReportAlternatives = true }).Validate(value);
        Assert.Equal(new[] {
            "/properties/port/anyOf",
            "/properties/port/anyOf/0/type",
            "/properties/port/anyOf/1/oneOf",
            "/properties/port/anyOf/1/oneOf/0/const",
            "/properties/port/anyOf/1/oneOf/1/pattern"
        }, result.Findings.Select(finding => finding.SchemaPath));
        Assert.All(result.Findings, finding => Assert.Equal("/port", finding.InstancePath));
    }

    [Theory]
    [InlineData("{\"oneOf\":[{\"type\":\"integer\"},{\"minimum\":1}]}", "2")] // two alternatives match, none failed
    [InlineData("{\"not\":{\"anyOf\":[{\"type\":\"string\"},{\"minimum\":1}]}}", "2")]
    public void OnlyGroupsWithoutAMatchReportAlternatives(string schema, string value) {
        var options = new JsonSchemaOptions { ReportAlternatives = true };

        Assert.Single(JsonSchema.Parse(schema, options).Validate(JsonData.Parse(value)).Findings);
    }

    // RFC 3986 allows an empty host and any number of port digits; only http itself asks for more.
    [Theory]
    [InlineData("https://", true)]
    [InlineData("https:///x", true)]
    [InlineData("https://a:99999/", true)]
    [InlineData("https://a:/", true)]
    [InlineData("https://a:8x/", false)]
    [InlineData("http://[v1.fe80::a+en1]/", true)]
    [InlineData("http://[v1]/", false)]
    [InlineData("http://[v.a]/", false)]
    [InlineData("http://[vx.a]/", false)]
    [InlineData("http://[v1.]/", false)]
    [InlineData("http://[v1.a@b]/", false)]
    public void UriFormatFollowsRfc3986(string uri, bool valid) =>
        Assert.Equal(valid, JsonSchema.Parse("{\"format\":\"uri\"}").IsValid(JsonData.CreateString(uri)));

    [Fact]
    public void UnpairedSurrogatesFailIdnHostname() {
        JsonSchema schema = JsonSchema.Parse("{\"format\":\"idn-hostname\"}");

        Assert.False(schema.IsValid(JsonData.CreateString("a\uD800b")));
    }

    [Fact]
    public void RelativeReferencesResolveAgainstARelativeBase() {
        var requested = new List<string>();
        var options = new JsonSchemaOptions {
            BaseUri = "schemas/root.json",
            ReferenceResolver = uri => {
                requested.Add(uri);
                return JsonData.Parse("{\"type\":\"string\"}");
            }
        };

        Assert.False(JsonSchema.Parse("{\"$ref\":\"child.json\"}", options).IsValid(JsonData.CreateNumber(1)));
        Assert.Equal(new[] { "schemas/child.json" }, requested);
    }

    [Fact]
    public void ValuesCannotBeBuiltDeeperThanTheNestingLimit() {
        JsonData value = JsonData.CreateNumber(1);
        for (int i = 0; i < 1024; i++) value = JsonData.CreateArray(new[] { value });

        Assert.Throws<ArgumentException>(() => JsonData.CreateArray(new[] { value }));
        Assert.Throws<ArgumentException>(() => JsonData.CreateObject(new[] { new KeyValuePair<string, JsonData>("a", value) }));
    }

    [Fact]
    public void UnresolvedReferencesFailInsideNot() {
        JsonSchema schema = JsonSchema.Parse("{\"not\":{\"$ref\":\"missing.json\"}}");

        JsonSchemaValidationResult result = schema.Validate(JsonData.CreateNumber(1));

        Assert.False(result.IsValid);
        Assert.Equal("$ref", Assert.Single(result.Findings).Keyword);
    }

    [Fact]
    public void ASchemaValueSharedByTwoResourcesResolvesAgainstEach() {
        JsonData shared = JsonData.Parse("{\"$ref\":\"child.json\"}");
        JsonData Resource(string id) => JsonData.CreateObject(new[] {
            new KeyValuePair<string, JsonData>("$id", JsonData.CreateString(id)),
            new KeyValuePair<string, JsonData>("properties", JsonData.CreateObject(new[] { new KeyValuePair<string, JsonData>("v", shared) }))
        });
        JsonData root = JsonData.CreateObject(new[] {
            new KeyValuePair<string, JsonData>("$defs", JsonData.CreateObject(new[] {
                new KeyValuePair<string, JsonData>("a", Resource("https://example.test/a/")),
                new KeyValuePair<string, JsonData>("b", Resource("https://example.test/b/"))
            })),
            new KeyValuePair<string, JsonData>("$ref", JsonData.CreateString("https://example.test/b/"))
        });
        var options = new JsonSchemaOptions {
            ReferenceResolver = uri => JsonData.Parse(uri == "https://example.test/a/child.json" ? "{\"type\":\"string\"}" : "{\"type\":\"number\"}")
        };

        Assert.True(JsonSchema.From(root, options).IsValid(JsonData.Parse("{\"v\":1}")));
    }

    [Theory]
    [InlineData("(?<>a)")]
    [InlineData("(?<1a>a)")]
    [InlineData("(?<a>a)\\k<>")]
    public void PatternsWithInvalidGroupNamesFailToLoad(string pattern) {
        JsonData schema = JsonData.CreateObject(new[] { new KeyValuePair<string, JsonData>("pattern", JsonData.CreateString(pattern)) });

        Assert.Throws<JsonSchemaException>(() => JsonSchema.From(schema));
    }

    [Fact]
    public void QueryOnlyReferencesKeepTheBasePath() {
        var requested = new List<string>();
        var options = new JsonSchemaOptions {
            BaseUri = "schemas/root.json",
            ReferenceResolver = uri => {
                requested.Add(uri);
                return JsonData.Parse("{\"type\":\"string\"}");
            }
        };

        Assert.False(JsonSchema.Parse("{\"$ref\":\"?version=2\"}", options).IsValid(JsonData.CreateNumber(1)));
        Assert.Equal(new[] { "schemas/root.json?version=2" }, requested);
    }

    [Theory]
    [InlineData("^[\uD83D\uDE00]$")]
    [InlineData("^[\\u{1F600}]$")]
    public void AstralCharactersInClassesFailToLoad(string pattern) {
        JsonData schema = JsonData.CreateObject(new[] { new KeyValuePair<string, JsonData>("pattern", JsonData.CreateString(pattern)) });

        Assert.Throws<JsonSchemaException>(() => JsonSchema.From(schema));
    }

    [Fact]
    public void UniqueItemsComparisonsCountAgainstTheStepLimit() {
        JsonSchema schema = JsonSchema.Parse("{\"uniqueItems\":true}", new JsonSchemaOptions { MaxEvaluationSteps = 1 });

        JsonSchemaFinding finding = Assert.Single(schema.Validate(JsonData.Parse("[1,1]")).Findings);

        Assert.Contains("MaxEvaluationSteps", finding.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void AliasedScalarsShareTheAnchoredValue() {
        JsonSchema schema = JsonSchema.Parse("{\"properties\":{\"b\":{\"maximum\":1}}}");

        JsonSchemaFinding finding = Assert.Single(YamlDocument.Parse("a: &x 5\nb: *x\n").Validate(schema).Findings);

        Assert.Equal("/b", finding.InstancePath);
        Assert.Equal(1, finding.Line);
    }

    [Fact]
    public void IntegerTagsOnNonIntegerTextKeepTheText() {
        JsonSchema schema = JsonSchema.Parse("{\"properties\":{\"n\":{\"const\":\"1.5\"}}}");

        Assert.True(YamlDocument.Parse("n: !!int 1.5\n").Validate(schema).IsValid);
    }

    [Fact]
    public void AMalformedBaseUriFailsToLoad() {
        JsonSchemaException error = Assert.Throws<JsonSchemaException>(() =>
            JsonSchema.Parse("{\"$ref\":\"child.json\"}", new JsonSchemaOptions { BaseUri = "http://[invalid" }));

        Assert.Contains("BaseUri", error.Message, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("schemas/root.json")]
    [InlineData(null)]
    public void DotSegmentsInRelativeReferencesFindEmbeddedResources(string? baseUri) {
        JsonSchema schema = JsonSchema.Parse("{\"$ref\":\"./sub/../child.json\",\"$defs\":{\"c\":{\"$id\":\"child.json\",\"type\":\"string\"}}}",
            new JsonSchemaOptions { BaseUri = baseUri });

        JsonSchemaValidationResult result = schema.Validate(JsonData.CreateNumber(1));

        Assert.Equal("type", Assert.Single(result.Findings).Keyword);
    }

    [Fact]
    public void YamlIntegersBeyondDecimalRangeStayExact() {
        JsonSchema schema = JsonSchema.Parse("{\"properties\":{\"n\":{\"const\":79228162514264337593543950337}}}");

        Assert.True(YamlDocument.Parse("n: 79228162514264337593543950337\n").Validate(schema).IsValid);
        Assert.False(YamlDocument.Parse("n: 79228162514264337593543950338\n").Validate(schema).IsValid);
    }

    [Fact]
    public void AReferencedSchemaThatFailsToCompileFailsEveryValidation() {
        var options = new JsonSchemaOptions { ReferenceResolver = _ => JsonData.Parse("{\"type\":\"string\",\"minLength\":-1}") };
        JsonSchema schema = JsonSchema.Parse("{\"$ref\":\"https://example.com/bad.json\"}", options);

        Assert.Throws<JsonSchemaException>(() => schema.Validate(JsonData.CreateString("abc")));
        Assert.Throws<JsonSchemaException>(() => schema.Validate(JsonData.CreateString("abc")));
    }

    // The suite passes the dialect as an option; schemas in the wild name it in $schema.
    [Theory]
    [InlineData("http://json-schema.org/draft-04/schema#", JsonSchemaDraft.Draft4, true)]
    [InlineData("http://json-schema.org/draft-07/schema#", JsonSchemaDraft.Draft7, true)]
    [InlineData("https://json-schema.org/draft/2019-09/schema", JsonSchemaDraft.Draft201909, true)]
    [InlineData("https://json-schema.org/draft/2020-12/schema", JsonSchemaDraft.Draft202012, true)]
    [InlineData("http://json-schema.org/draft-03/schema#", JsonSchemaDraft.Draft202012, false)]
    [InlineData("https://json-schema.org/custom/draft-07", JsonSchemaDraft.Draft7, false)]
    [InlineData("https://example.com/my-dialect", JsonSchemaDraft.Draft202012, false)]
    [InlineData("https://example.com/draft-04/extended", JsonSchemaDraft.Draft4, false)]
    public void SchemaKeywordSelectsTheDialectAndUnknownOnesAreReported(string uri, JsonSchemaDraft draft, bool known) {
        JsonSchema schema = JsonSchema.Parse("{\"$schema\":\"" + uri + "\",\"type\":\"integer\"}");

        JsonSchemaValidationResult result = schema.Validate(JsonData.CreateNumber(1));

        Assert.Equal(draft, schema.Draft);
        Assert.True(result.IsValid);
        Assert.Equal(known ? Array.Empty<string>() : new[] { "$schema: " + uri }, result.UncheckedFormats);
    }

    [Fact]
    public void CustomFormatsAreCheckedBeforeBuiltInOnes() {
        var options = new JsonSchemaOptions {
            FormatChecker = (format, text) => format switch {
                "color" => text.StartsWith("#", StringComparison.Ordinal),
                "email" => text.EndsWith("@example.com", StringComparison.Ordinal),
                _ => null
            }
        };
        JsonSchema schema = JsonSchema.Parse("""{"prefixItems":[{"format":"color"},{"format":"email"},{"format":"date"},{"format":"size"}]}""", options);

        JsonSchemaValidationResult result = schema.Validate(JsonData.Parse("[\"red\",\"a@example.org\",\"today\",\"XL\"]"));

        Assert.Equal(new[] { "/0", "/1", "/2" }, result.Findings.Select(finding => finding.InstancePath));
        Assert.Equal(new[] { "size" }, result.UncheckedFormats);
        Assert.True(schema.IsValid(JsonData.Parse("[\"#f00\",\"a@example.com\"]")));
    }

    [Fact]
    public void EmbeddedResourcesKeepTheirOwnDialect() {
        JsonSchema schema = JsonSchema.Parse("""
            {
              "$schema": "https://json-schema.org/draft/2020-12/schema",
              "properties": {
                "old": { "$ref": "https://example.com/old" },
                "odd": { "not": { "$ref": "https://example.com/odd" } },
                "new": { "exclusiveMaximum": 10 }
              },
              "$defs": {
                "old": {
                  "$schema": "http://json-schema.org/draft-04/schema#", "id": "https://example.com/old",
                  "items": [{ "maximum": 10, "exclusiveMaximum": true }], "additionalItems": false
                },
                "odd": { "$schema": "https://example.com/dialect", "$id": "https://example.com/odd", "type": "string" }
              }
            }
            """);

        JsonSchemaValidationResult result = schema.Validate(JsonData.Parse("{\"old\":[10,1],\"new\":10}"));

        Assert.Equal(new[] { "/properties/old/$ref/items/0/exclusiveMaximum", "/properties/old/$ref/additionalItems", "/properties/new/exclusiveMaximum" },
            result.Findings.Select(finding => finding.SchemaPath));
        Assert.Empty(result.UncheckedFormats);
        // An unknown dialect counts only once a value reaches it, inside 'not' as well.
        Assert.Equal(new[] { "$schema: https://example.com/dialect" }, schema.Validate(JsonData.Parse("{\"odd\":1}")).UncheckedFormats);
    }

    [Theory]
    [InlineData("true")]
    [InlineData("{}")]
    public void AnUnknownDialectIsReportedForEverySchemaInItsResource(string accept) {
        var options = new JsonSchemaOptions { ReferenceResolver = _ => JsonData.Parse("{\"$schema\":\"https://example.test/custom\",\"$defs\":{\"accept\":" + accept + "}}") };

        JsonSchemaValidationResult result = JsonSchema.Parse("{\"$ref\":\"https://example.test/ext#/$defs/accept\"}", options).Validate(JsonData.CreateNumber(1));

        Assert.True(result.IsValid);
        Assert.Equal(new[] { "$schema: https://example.test/custom" }, result.UncheckedFormats);
    }

    [Theory]
    [InlineData("http://json-schema.org/draft-04/schema#", "id")]
    [InlineData("http://json-schema.org/draft-07/schema#", "$id")]
    public void AnIdentifierWithAFragmentSetsTheBaseUriAndAnAnchor(string dialect, string keyword) {
        var requested = new List<string>();
        var options = new JsonSchemaOptions {
            ReferenceResolver = uri => {
                requested.Add(uri);
                return JsonData.Parse("{\"type\":\"string\"}");
            }
        };
        JsonSchema schema = JsonSchema.Parse("""
            {
              "$schema": "DIALECT", "ID": "https://example.com/dir/root#top",
              "properties": {
                "child": { "$ref": "child.json" }, "again": { "$ref": "#top" },
                "first": { "$ref": "other/part#one" }, "second": { "$ref": "other/part#two" }
              },
              "definitions": {
                "one": { "ID": "other/part#one", "properties": { "x": { "$ref": "leaf.json" } } },
                "two": { "ID": "other/part#two", "type": "integer" }
              }
            }
            """.Replace("DIALECT", dialect).Replace("ID", keyword), options);

        JsonSchemaValidationResult result = schema.Validate(JsonData.Parse("""{"child":1,"again":{"child":2},"first":{"x":3},"second":"text"}"""));

        Assert.Equal(new[] { "/child", "/again/child", "/first/x", "/second" }, result.Findings.Select(finding => finding.InstancePath));
        Assert.Equal(new[] { "https://example.com/dir/child.json", "https://example.com/dir/other/leaf.json" }, requested);
    }

    [Fact]
    public void ReusedAnchorsCountTheirFullDepth() {
        var yaml = new StringBuilder("n0: &n0 [0]\n");
        for (int i = 1; i <= 600; i++) yaml.Append('n').Append(i).Append(": &n").Append(i).Append(" [*n").Append(i - 1).Append("]\n");

        // Loading allows the chain; converting it must still stop at 512 levels.
        YamlDocument document = YamlDocument.Parse(yaml.ToString(), new YamlLoadOptions { MaxDepth = 10_000, MaxAliasExpansion = 10_000_000 });

        Assert.Throws<InvalidOperationException>(() => document.ToJsonData());
    }
}
