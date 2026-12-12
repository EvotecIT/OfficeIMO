using OfficeIMO;
using System.Globalization;
using System.Text.Json;
using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Project;

internal static class ScheduleCorpus {
    private static readonly string[] InputFormats = [".xml", ".mpp"];
    private static readonly string[] RequiredTaskFields = [
        "Start", "Finish", "Duration", "DurationFormat", "EarlyStart", "EarlyFinish",
        "LateStart", "LateFinish", "TotalSlack", "FreeSlack", "Critical"
    ];
    private static readonly string[] BaseScheduleScenarios = ["delivery", "relationships", "calendars"];
    private static readonly string[] BaseNonScheduleScenarios = ["actuals", "empty", "custom-fields", "resources"];
    private static readonly IReadOnlyDictionary<string, (string[] Required, string[] Excluded)> CheckedInSuites =
        new Dictionary<string, (string[] Required, string[] Excluded)>(StringComparer.OrdinalIgnoreCase) {
            ["Project2024"] = (BaseScheduleScenarios, BaseNonScheduleScenarios),
            ["Project2024Mpp12"] = (BaseScheduleScenarios, BaseNonScheduleScenarios),
            ["Project2024Semantics"] = (["constraints", "backward", "work-cost", "rich-fields"], []),
            ["Project2024WorkWeeks"] = (["working-weeks"], []),
            ["Project2024Rotation"] = (["Boundary", "Boundary12", "Daily", "Ends", "Ends12", "Months", "Months12",
                "Multi", "Rotation", "Rotation12", "Shift", "Shift12"], []),
            ["Project2024Interactions"] = (["mixed", "span", "external"], [])
        };

    private readonly record struct FixturePair(string Name, string XmlPath, string NativePath);

    internal static int Run(string source, string output) {
        if (Directory.Exists(output)) throw new IOException("Choose a new output directory.");
        Directory.CreateDirectory(output);

        var comparisons = new List<object>();
        var differences = new List<object>();
        FixturePair[] scenarios;
        try {
            scenarios = FindScenarios(source, differences);
        } catch (Exception exception) when (exception is IOException or InvalidDataException or JsonException) {
            differences.Add(new { fixture = "manifest.json", code = "PROJECT_SCHEDULE_CORPUS_MANIFEST", message = exception.Message });
            scenarios = [];
        }

        foreach (var scenario in scenarios) {
            try {
                CompareScenario(scenario, comparisons, differences);
            } catch (Exception exception) when (exception is IOException or InvalidDataException or XmlException or FormatException) {
                differences.Add(new { fixture = scenario.Name, code = "PROJECT_SCHEDULE_CORPUS_INPUT", message = exception.Message });
            }
        }

        if (comparisons.Count == 0 && differences.Count == 0)
            differences.Add(new { fixture = source, code = "PROJECT_SCHEDULE_CORPUS_EMPTY", message = "No qualified schedule cases were declared. Supply a fixture directory with a manifest and paired XML and MPP files." });

        File.WriteAllText(Path.Combine(output, "schedule-comparison.json"),
            JsonSerializer.Serialize(new { comparisons, differences }, new JsonSerializerOptions { WriteIndented = true }));
        Console.WriteLine(JsonSerializer.Serialize(new { fixtures = comparisons.Count, differences = differences.Count, details = differences }));
        return differences.Count == 0 ? 0 : 1;
    }

    private static FixturePair[] FindScenarios(string source, List<object> differences) {
        string manifestPath = Path.Combine(source, "manifest.json");
        using var manifest = JsonDocument.Parse(File.ReadAllText(manifestPath));
        if (manifest.RootElement.ValueKind != JsonValueKind.Object
            || !manifest.RootElement.TryGetProperty("files", out var files)
            || files.ValueKind != JsonValueKind.Array)
            throw new InvalidDataException("manifest.json must contain a files array.");

        var declared = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var file in files.EnumerateArray()) {
            if (file.ValueKind != JsonValueKind.Object || !file.TryGetProperty("file", out var entry)
                || entry.ValueKind != JsonValueKind.String || entry.GetString() is not { Length: > 0 } fileName)
                throw new InvalidDataException("Every manifest.json files entry must have a file name.");
            if (!IsPortableLeafName(fileName))
                throw new InvalidDataException($"manifest.json entry '{fileName}' must be a portable leaf file name in the corpus directory.");
            if (IsScheduleFile(fileName) && Path.GetFileNameWithoutExtension(fileName).Length == 0)
                throw new InvalidDataException($"manifest.json entry '{fileName}' must include a schedule case name.");
            if (!declared.Add(fileName))
                throw new InvalidDataException($"manifest.json declares '{fileName}' more than once.");
        }

        string corpus = Path.GetFileName(Path.TrimEndingDirectorySeparator(Path.GetFullPath(source)));
        string[] required = [];
        string[] excluded = [];
        if (CheckedInSuites.TryGetValue(corpus, out var suite))
            (required, excluded) = suite;

        // A named repository suite still requires its schedule cases if both files and declarations disappear.
        // Its known non-schedule fixtures are excluded here only; a custom manifest can declare those names as cases.
        var known = CheckedInSuites.Values.SelectMany(static item => item.Required).Distinct(StringComparer.OrdinalIgnoreCase)
            .Where(name => required.Contains(name, StringComparer.OrdinalIgnoreCase)
                || InputFormats.Any(format => File.Exists(Path.Combine(source, name + format))));
        var scenarios = known.Concat(declared.Where(IsScheduleFile).Select(static name => Path.GetFileNameWithoutExtension(name)))
            .Distinct(StringComparer.OrdinalIgnoreCase);
        var complete = new List<FixturePair>();
        foreach (string scenario in scenarios) {
            if (excluded.Contains(scenario, StringComparer.OrdinalIgnoreCase)) continue;
            string? xmlPath = GetInput(".xml");
            string? nativePath = GetInput(".mpp");
            if (xmlPath != null && nativePath != null) complete.Add(new FixturePair(scenario, xmlPath, nativePath));

            string? GetInput(string format) {
                string expectedName = scenario + format;
                if (!declared.TryGetValue(expectedName, out var fileName)) {
                    differences.Add(new {
                        fixture = scenario, format, code = "PROJECT_SCHEDULE_CORPUS_MISSING_INPUT",
                        message = $"Declare '{expectedName}' in manifest.json for this schedule case."
                    });
                    return null;
                }
                string path = Path.Combine(source, fileName);
                if (File.Exists(path)) return path;
                differences.Add(new {
                    fixture = scenario, format, code = "PROJECT_SCHEDULE_CORPUS_MISSING_INPUT",
                    message = $"Restore the declared fixture '{fileName}' to the corpus."
                });
                return null;
            }
        }
        return complete.ToArray();
    }

    private static bool IsScheduleFile(string name) =>
        InputFormats.Contains(Path.GetExtension(name), StringComparer.OrdinalIgnoreCase);

    private static bool IsPortableLeafName(string name) =>
        !name.EndsWith(' ') && !name.EndsWith('.') && !name.Any(char.IsControl)
        && name.IndexOfAny(['/', '\\', ':', '*', '?', '"', '<', '>', '|']) < 0;

    private static void CompareScenario(FixturePair scenario, List<object> comparisons, List<object> differences) {
        string fixture = scenario.Name;
        string referencePath = scenario.XmlPath;
        string referenceName = Path.GetFileName(referencePath);
        using var reader = XmlReader.Create(referencePath, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit });
        XElement root = XDocument.Load(reader).Root ?? throw new InvalidDataException($"The producer reference '{referenceName}' has no root.");
        XNamespace ns = root.Name.Namespace;
        var referenceTasks = ReadExpectedTasks(root, referenceName);
        using var expectedDocument = ProjectDocument.Load(referencePath);
        var expectedTasks = expectedDocument.AllTasks.ToDictionary(task => task.Uid);

        foreach (string format in InputFormats) {
            using var nativeDocument = format == ".mpp" ? ProjectDocument.Load(scenario.NativePath) : null;
            if (nativeDocument != null && nativeDocument.NativeInfo is not { IsTemplate: false }) {
                differences.Add(new {
                    fixture, format, code = "PROJECT_SCHEDULE_CORPUS_FORMAT",
                    message = "The .mpp input must contain a native project file."
                });
                continue;
            }
            var document = nativeDocument ?? expectedDocument;
            long revision = document.Revision;
            var result = document.CalculateSchedule();
            foreach (var diagnostic in result.Report.Diagnostics.Where(d => d.Severity == OfficeDiagnosticSeverity.Error))
                differences.Add(new { fixture, format, code = diagnostic.Code, location = diagnostic.Location, message = diagnostic.Message });

            var seen = new HashSet<int>();
            foreach (var actual in result.Tasks) {
                int taskUid = actual.TaskUid;
                if (!seen.Add(taskUid)) {
                    differences.Add(new { fixture, format, taskUid, code = "PROJECT_SCHEDULE_CORPUS_DUPLICATE_TASK", message = "The calculation returned this task UID more than once." });
                    continue;
                }
                if (!referenceTasks.TryGetValue(taskUid, out var raw)) {
                    differences.Add(new { fixture, format, taskUid, code = "PROJECT_SCHEDULE_CORPUS_UNEXPECTED_TASK", message = "This result task UID is absent from the expected producer schedule." });
                    continue;
                }
                if (!expectedTasks.TryGetValue(taskUid, out var expected)) {
                    differences.Add(new { fixture, format, taskUid, code = "PROJECT_SCHEDULE_CORPUS_REFERENCE_TASK", message = "The XML reader omitted this producer task UID." });
                    continue;
                }

                void CompareField(string field, object? expectedValue, object actualValue) {
                    if (!Equals(expectedValue, actualValue))
                        differences.Add(new { fixture, format, taskUid, task = expected.Name, field, expected = expectedValue, actual = actualValue });
                }

                CompareField("Start", (DateTime)raw.Element(ns + "Start")!, actual.Start);
                CompareField("Finish", (DateTime)raw.Element(ns + "Finish")!, actual.Finish);
                var duration = expected.Duration ?? throw new InvalidDataException($"The producer reference '{referenceName}' has an unreadable Duration for task UID {taskUid}.");
                if (duration.Value != actual.Duration.Value || duration.Unit != actual.Duration.Unit || duration.IsElapsed != actual.Duration.IsElapsed)
                    differences.Add(new { fixture, format, taskUid, task = expected.Name, field = "Duration", expected = duration, actual = actual.Duration });
                foreach (var (property, actualDate) in new[] {
                    ("EarlyStart", actual.EarlyStart), ("EarlyFinish", actual.EarlyFinish),
                    ("LateStart", actual.LateStart), ("LateFinish", actual.LateFinish)
                }) {
                    CompareField(property, (DateTime)raw.Element(ns + property)!, actualDate);
                }
                foreach (var (property, actualMinutes) in new[] { ("TotalSlack", actual.TotalSlackMinutes), ("FreeSlack", actual.FreeSlackMinutes) }) {
                    CompareField(property, (decimal)raw.Element(ns + property)! / 10m, actualMinutes);
                }
                CompareField("Critical", (bool)raw.Element(ns + "Critical")!, actual.IsCritical);
            }

            foreach (int taskUid in referenceTasks.Keys.Where(uid => !seen.Contains(uid))) {
                string? task = (string?)referenceTasks[taskUid].Element(ns + "Name");
                differences.Add(new { fixture, format, taskUid, task, code = "PROJECT_SCHEDULE_CORPUS_MISSING_TASK", message = "The calculation returned no result for this expected producer task UID." });
            }

            if (document.Revision != revision) throw new InvalidOperationException("Calculation mutated the document.");
            comparisons.Add(new { fixture, format, revision, results = result.Tasks, diagnostics = result.Report.Diagnostics });
        }
    }

    private static Dictionary<int, XElement> ReadExpectedTasks(XElement root, string referenceName) {
        XNamespace ns = root.Name.Namespace;
        var rows = root.Element(ns + "Tasks") ?? throw new InvalidDataException($"The producer reference '{referenceName}' has no Tasks collection.");
        var seen = new HashSet<int>();
        var expected = new Dictionary<int, XElement>();
        foreach (var row in rows.Elements(ns + "Task")) {
            if (!int.TryParse((string?)row.Element(ns + "UID"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int uid))
                throw new InvalidDataException($"The producer reference '{referenceName}' contains a task with a missing or invalid UID.");
            if (!seen.Add(uid))
                throw new InvalidDataException($"The producer reference '{referenceName}' repeats task UID {uid}.");

            // This corpus compares active task rows, including the project summary, with an independent producer export.
            var placeholder = (bool?)row.Element(ns + "IsNull");
            var active = (bool?)row.Element(ns + "Active");
            if (placeholder == true || active == false) continue;
            foreach (string field in RequiredTaskFields) {
                if (row.Element(ns + field) == null)
                    throw new InvalidDataException($"The producer reference '{referenceName}' has no {field} for task UID {uid}.");
            }
            expected.Add(uid, row);
        }

        if (expected.Count == 0)
            throw new InvalidDataException($"The producer reference '{referenceName}' has no active, non-placeholder task rows to compare.");
        return expected;
    }
}
