using OfficeIMO.Json;
using OfficeIMO.Tests;
using Xunit;

namespace OfficeIMO.Json.Tests;

/// <summary>Runs the official JSONPath compliance test suite and the community JSON Patch suite, whose cases are listed when one fails.</summary>
public sealed class JsonPathTestSuiteTests {
    private static JsonData Read(string suite, string file) =>
        JsonData.Parse(File.ReadAllText(Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Json", suite, file)));

    [Fact]
    public void JsonPathPassesTheComplianceSuite() {
        Assert.True(Read("jsonpath-compliance-test-suite", "cts.json").TryGetProperty("tests", out JsonData tests));
        Assert.NotEmpty(tests.Items);
        var failures = new List<string>();
        foreach (JsonData test in tests.Items) {
            string selector = JsonPointer.Find(test, "/selector")!.GetString();
            string? failure = RunQuery(test, selector);
            if (failure is not null) failures.Add(JsonPointer.Find(test, "/name")!.GetString() + " | " + selector + " -> " + failure);
        }
        Assert.True(failures.Count == 0, failures.Count + " failures:\n" + string.Join("\n", failures));
    }

    private static string? RunQuery(JsonData test, string selector) {
        JsonPath path;
        bool invalid = test.TryGetProperty("invalid_selector", out JsonData flag) && flag.GetBoolean();
        try {
            path = JsonPath.Parse(selector);
        } catch (FormatException error) {
            return invalid ? null : "refused: " + error.Message;
        }
        if (invalid) return "accepted an invalid query";
        IReadOnlyList<JsonPathMatch> matches = path.Select(JsonPointer.Find(test, "/document")!).ToArray();
        JsonData values = JsonData.CreateArray(matches.Select(match => match.Value));
        JsonData paths = JsonData.CreateArray(matches.Select(match => JsonData.CreateString(match.Path)));
        // Where the order of an object's members is open, the suite lists every allowed result.
        bool passes = test.TryGetProperty("result", out JsonData result)
            ? JsonData.DeepEquals(result, values) && JsonData.DeepEquals(JsonPointer.Find(test, "/result_paths"), paths)
            : Enumerable.Range(0, JsonPointer.Find(test, "/results")!.Items.Count).Any(index =>
                JsonData.DeepEquals(JsonPointer.Find(test, "/results/" + index), values) && JsonData.DeepEquals(JsonPointer.Find(test, "/results_paths/" + index), paths));
        return passes ? null : "returned " + values + " at " + paths;
    }

    [Theory]
    [InlineData("tests.json")]
    [InlineData("spec_tests.json")]
    public void JsonPatchPassesTheCommunitySuite(string file) {
        JsonData tests = Read("json-patch-tests", file);
        Assert.NotEmpty(tests.Items);
        var failures = new List<string>();
        for (int index = 0; index < tests.Items.Count; index++) {
            JsonData test = tests.Items[index];
            // The suite marks cases it does not vouch for as disabled, and separates groups with entries that hold only a comment.
            if (test.TryGetProperty("disabled", out JsonData disabled) && disabled.GetBoolean() || !test.TryGetProperty("patch", out JsonData patch)) continue;
            string? failure = ApplyPatch(test, patch);
            if (failure is not null) failures.Add(index + " " + JsonPointer.Find(test, "/comment") + " | " + patch + " -> " + failure);
        }
        Assert.True(failures.Count == 0, failures.Count + " failures:\n" + string.Join("\n", failures));
    }

    private static string? ApplyPatch(JsonData test, JsonData patch) {
        bool hasExpected = test.TryGetProperty("expected", out JsonData expected);
        try {
            JsonData changed = JsonPatch.Parse(patch.ToString()).Apply(JsonPointer.Find(test, "/doc")!);
            if (test.TryGetProperty("error", out JsonData error)) return "applied, but should fail: " + error;
            return !hasExpected || JsonData.DeepEquals(expected, changed) ? null : "gave " + changed;
        } catch (JsonPatchException error) {
            return test.TryGetProperty("error", out _) ? null : "failed: " + error.Message;
        }
    }
}
