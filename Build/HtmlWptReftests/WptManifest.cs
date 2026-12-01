using System.Text.Json;

internal sealed record WptTest(string Area, string Url, string Path, bool Print,
    IReadOnlyList<WptReference> References, JsonElement Metadata);
internal sealed record WptReference(string Url, string Relation);
internal readonly record struct Interval(int Min, int Max) {
    internal bool Contains(int value) => value >= Min && value <= Max;
    internal static Interval Read(JsonElement pair) => new(pair[0].GetInt32(), pair[1].GetInt32());
}
internal readonly record struct FuzzyBounds(Interval Channel, Interval Pixels);

internal static class WptManifest {
    internal const string Revision = "d63987ce254c38880525061eb87949f3f56716a8";
    internal static readonly string[] Areas = [
        "CSS2", "css-page", "css-break", "css-tables", "css-text", "css-fonts",
        "css-backgrounds", "css-multicol", "selectors"
    ];

    internal static IEnumerable<WptTest> Read(JsonElement manifest) {
        if (manifest.GetProperty("version").GetInt32() != 9 || manifest.GetProperty("url_base").GetString() != "/") {
            throw new InvalidDataException("Expected a WPT version 9 manifest mounted at /.");
        }

        JsonElement items = manifest.GetProperty("items");
        JsonElement screen = items.GetProperty("reftest").GetProperty("css");
        JsonElement print = items.GetProperty("print-reftest").GetProperty("css");
        foreach (string area in Areas) {
            var tests = new List<WptTest>();
            if (screen.TryGetProperty(area, out JsonElement screenTree)) {
                ReadTree(screenTree, "css/" + area, area, false, tests);
            }
            if (print.TryGetProperty(area, out JsonElement printTree)) {
                ReadTree(printTree, "css/" + area, area, true, tests);
            }
            if (tests.Count == 0) throw new InvalidDataException($"No manifest entries for css/{area}.");
            foreach (WptTest test in tests.OrderBy(test => test.Url, StringComparer.Ordinal)) yield return test;
        }
    }

    private static void ReadTree(JsonElement tree, string directory, string area, bool print, List<WptTest> tests) {
        foreach (JsonProperty entry in tree.EnumerateObject()) {
            string path = directory + "/" + entry.Name;
            if (entry.Value.ValueKind == JsonValueKind.Object) {
                ReadTree(entry.Value, path, area, print, tests);
                continue;
            }

            // Leaf arrays begin with the source hash, followed by one entry per URL variant.
            foreach (JsonElement item in entry.Value.EnumerateArray().Skip(1)) {
                string url = "/" + (item[0].GetString() ?? path);
                var references = item[1].EnumerateArray()
                    .Select(reference => new WptReference(reference[0].GetString()!, reference[1].GetString()!))
                    .ToArray();
                if (references.Length == 0 || references.Any(reference => reference.Relation is not ("==" or "!="))) {
                    throw new InvalidDataException($"Invalid reference list for {url}.");
                }
                tests.Add(new WptTest(area, url, path, print, references, item[2]));
            }
        }
    }

    internal static FuzzyBounds FuzzyFor(WptTest test, WptReference reference) {
        if (!test.Metadata.TryGetProperty("fuzzy", out JsonElement entries)) return default;
        FuzzyBounds fallback = default;
        foreach (JsonElement item in entries.EnumerateArray()) {
            JsonElement key = item[0];
            var bounds = new FuzzyBounds(Interval.Read(item[1][0]), Interval.Read(item[1][1]));
            if (key.ValueKind == JsonValueKind.Null) {
                fallback = bounds;
            } else if (key[0].GetString() == test.Url && key[1].GetString() == reference.Url
                       && key[2].GetString() == reference.Relation) {
                return bounds;
            }
        }
        return fallback;
    }

    internal static bool SelectPage(WptTest test, string url, int page) {
        if (!test.Metadata.TryGetProperty("page_ranges", out JsonElement byUrl)
            || !byUrl.TryGetProperty(url, out JsonElement ranges)) return true;

        foreach (JsonElement range in ranges.EnumerateArray()) {
            int start = range[0].ValueKind == JsonValueKind.Null ? 1 : range[0].GetInt32();
            int end = range.GetArrayLength() == 1 ? start
                : range[1].ValueKind == JsonValueKind.Null ? int.MaxValue : range[1].GetInt32();
            if (page >= start && page <= end) return true;
        }
        return false;
    }
}
