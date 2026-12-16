using OfficeIMO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text.Json;
using System.Text.Json.Serialization;
using OfficeIMO.Drawing;
using OfficeIMO.Html;

if (args.Length != 3 && args.Length != 4) {
    Console.Error.WriteLine("Usage: <WPT checkout> <WPT MANIFEST.json> <output directory> [exact test URL]");
    return 2;
}

var json = new JsonSerializerOptions(JsonSerializerDefaults.Web);
json.Converters.Add(new JsonStringEnumConverter(JsonNamingPolicy.CamelCase));
byte[] manifestBytes = File.ReadAllBytes(args[1]);
using JsonDocument manifest = JsonDocument.Parse(manifestBytes);
WptTest[] tests = WptManifest.Read(manifest.RootElement)
    .Where(test => args.Length == 3 || test.Url == args[3]).ToArray();
if (tests.Length == 0) {
    Console.Error.WriteLine($"Test URL is absent from the selection: {args[3]}");
    return 2;
}

string output = Path.GetFullPath(args[2]);
Directory.CreateDirectory(output);
var renderer = new WptRenderer(Path.TrimEndingDirectorySeparator(Path.GetFullPath(args[0])));
var areas = new List<AreaTotals>();
var referenceCache = new Dictionary<(string Url, bool Print), IReadOnlyList<OfficeImageExportResult>>();
var cacheOrder = new Queue<(string Url, bool Print)>();
string detailPath = Path.Combine(output, "cases.jsonl");
await using (var details = new StreamWriter(detailPath)) {
    foreach (IGrouping<string, WptTest> group in tests.GroupBy(test => test.Area)) {
        int[] counts = new int[Enum.GetValues<Status>().Length];
        int printCases = 0;
        foreach (WptTest test in group) {
            CaseResult result = await Run(test);
            counts[(int)result.Status]++;
            if (test.Print) printCases++;
            await details.WriteLineAsync(JsonSerializer.Serialize(result, json));
        }

        var totals = new AreaTotals("css/" + group.Key, group.Count(), printCases, counts[(int)Status.Pass],
            counts[(int)Status.Fail], counts[(int)Status.Error], counts[(int)Status.Unsupported]);
        areas.Add(totals);
        Console.WriteLine(JsonSerializer.Serialize(totals, json));
    }
}

var summaryJson = new JsonSerializerOptions(json) { WriteIndented = true };
var report = new {
    SchemaVersion = 1,
    Scope = "Selected reftest subset",
    WptRevision = WptManifest.Revision,
    WptManifestSha256 = Convert.ToHexStringLower(SHA256.HashData(manifestBytes)),
    RendererVersion = typeof(HtmlRenderEngine).Assembly.GetCustomAttribute<AssemblyInformationalVersionAttribute>()?.InformationalVersion,
    Platform = RuntimeInformation.OSDescription,
    Architecture = RuntimeInformation.ProcessArchitecture.ToString(),
    Runtime = RuntimeInformation.FrameworkDescription,
    ScreenViewportCssPixels = new { Width = 800, Height = 600 },
    DefaultPrintPageInches = new { Width = 5, Height = 3, Margin = 0.5 },
    RasterDpi = 96,
    Areas = areas,
    Total = new AreaTotals("All selected directories", areas.Sum(area => area.Selected), areas.Sum(area => area.PrintCases),
        areas.Sum(area => area.Pass), areas.Sum(area => area.Fail), areas.Sum(area => area.Error), areas.Sum(area => area.Unsupported))
};
File.WriteAllText(Path.Combine(output, "summary.json"), JsonSerializer.Serialize(report, summaryJson) + "\n");
return 0;

async Task<CaseResult> Run(WptTest test) {
    var relations = new List<ReferenceResult>();
    try {
        if (test.Metadata.TryGetProperty("testdriver", out JsonElement driver) && driver.GetBoolean()) {
            throw new UnsupportedReftest("Requires WPT testdriver and user input.");
        }

        IReadOnlyList<OfficeImageExportResult> actual = SelectPages(test, test.Url, await renderer.Render(test, test.Url, test.Path));
        if (args.Length == 4) SavePages(actual, "test");
        for (int i = 0; i < test.References.Count; i++) {
            WptReference reference = test.References[i];
            try {
                IReadOnlyList<OfficeImageExportResult> expected = SelectPages(test, reference.Url, await RenderReference(test, reference.Url));
                if (args.Length == 4) SavePages(expected, $"ref-{i + 1}");
                FuzzyBounds bounds = WptManifest.FuzzyFor(test, reference);
                ImageComparison comparison = PixelComparison.Compare(actual, expected, bounds);
                Status status = comparison.Equal == (reference.Relation == "==") ? Status.Pass : Status.Fail;
                relations.Add(new ReferenceResult(reference, status, null, bounds, comparison));
            } catch (UnsupportedReftest exception) {
                relations.Add(new ReferenceResult(reference, Status.Unsupported, exception.Message, null, null));
            } catch (Exception exception) when (exception is not OutOfMemoryException) {
                relations.Add(new ReferenceResult(reference, Status.Error, Describe(exception), null, null));
            }
        }

        ReferenceResult? incomplete = relations.FirstOrDefault(relation => relation.Status == Status.Error)
            ?? relations.FirstOrDefault(relation => relation.Status == Status.Unsupported);
        if (incomplete != null) return Result(incomplete.Status, incomplete.Reason);

        ReferenceResult[] matches = relations.Where(relation => relation.Reference.Relation == "==").ToArray();
        bool passed = (matches.Length == 0 || matches.Any(relation => relation.Status == Status.Pass))
            && relations.Where(relation => relation.Reference.Relation == "!=").All(relation => relation.Status == Status.Pass);
        return Result(passed ? Status.Pass : Status.Fail, passed ? null : "Reference assertion failed.");
    } catch (UnsupportedReftest exception) {
        return Result(Status.Unsupported, exception.Message);
    } catch (Exception exception) when (exception is not OutOfMemoryException) {
        return Result(Status.Error, Describe(exception));
    }

    CaseResult Result(Status status, string? reason) => new(test.Url, test.Print, status, reason, relations);
}

async Task<IReadOnlyList<OfficeImageExportResult>> RenderReference(WptTest test, string url) {
    // Custom viewport metadata is rejected during source rendering. The remaining rendering
    // inputs are the URL and profile. Apply each test's page ranges after looking up the image.
    var key = (url, test.Print);
    if (referenceCache.TryGetValue(key, out IReadOnlyList<OfficeImageExportResult>? pages)) return pages;
    pages = await renderer.Render(test, url);
    if (pages.Count == 1 && pages[0].Bytes.Length <= 256 * 1024) {
        if (cacheOrder.Count == 128) referenceCache.Remove(cacheOrder.Dequeue());
        referenceCache.Add(key, pages);
        cacheOrder.Enqueue(key);
    }
    return pages;
}

static IReadOnlyList<OfficeImageExportResult> SelectPages(WptTest test, string url,
    IReadOnlyList<OfficeImageExportResult> pages) {
    OfficeImageExportResult[] selected = pages.Where((_, index) => WptManifest.SelectPage(test, url, index + 1)).ToArray();
    if (selected.Length == 0) throw new InvalidDataException($"No rendered page fell in the selected page ranges ({url}).");
    return selected;
}

void SavePages(IReadOnlyList<OfficeImageExportResult> pages, string name) {
    for (int i = 0; i < pages.Count; i++) {
        File.WriteAllBytes(Path.Combine(output, $"{name}-{i + 1}.png"), pages[i].Bytes);
    }
}

static string Describe(Exception error) => $"{error.GetType().Name}: {error.Message}";

internal enum Status { Pass, Fail, Error, Unsupported }
internal sealed record CaseResult(string Url, bool Print, Status Status, string? Reason, IReadOnlyList<ReferenceResult> References);
internal sealed record ReferenceResult(WptReference Reference, Status Status, string? Reason, FuzzyBounds? Bounds, ImageComparison? Comparison);
internal sealed record AreaTotals(string Directory, int Selected, int PrintCases, int Pass, int Fail, int Error, int Unsupported);
