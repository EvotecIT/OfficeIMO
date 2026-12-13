using MPXJ.Net;
using System.Security.Cryptography;
using System.Text.Json;

// An opt-in independent file reader/writer oracle. This project is intentionally
// outside the OfficeIMO solution and has no runtime or package consumers.
if (args.Length == 3 && args[0] == "localized-mpx") {
    string directory = Path.GetFullPath(args[2]);
    if (Directory.Exists(directory)) throw new IOException("Choose a new output directory.");
    var schedule = new UniversalProjectReader().Read(Path.GetFullPath(args[1]));
    Directory.CreateDirectory(directory);
    foreach (string language in new[] { "de", "es", "fr", "it", "pt" }) {
        var writer = new org.mpxj.mpx.MPXWriter();
        writer.setLocale(org.mpxj.mpx.MPXWriter.getSupportedLocales().Single(l => l.toString() == language));
        writer.setUseLocaleDefaults(true);
        var stream = new java.io.FileOutputStream(Path.Combine(directory, language + ".mpx"));
        try { writer.write(schedule.JavaObject, stream); }
        finally { stream.close(); }
    }
    return 0;
}
if (args.Length == 3 && args[0] == "raw-work") {
    string path = Path.GetFullPath(args[1]);
    string hash = Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(path)));
    var file = new UniversalProjectReader().Read(path);
    var intervals = new List<object>();
    foreach (org.mpxj.ResourceAssignment assignment in file.JavaObject.getResourceAssignments().toArray()) {
        void Capture(java.util.List rows, int type) {
            foreach (org.mpxj.TimephasedItem item in rows.toArray()) {
                var work = (org.mpxj.Duration)item.getTotalAmount();
                if (work.getUnits() != org.mpxj.TimeUnit.MINUTES)
                    throw new InvalidDataException("This proof requires raw work in minutes.");
                intervals.Add(new {
                    uid = assignment.getUniqueID().intValue(), type,
                    start = item.getStart().toString(), finish = item.getFinish().toString(), minutes = work.getDuration()
                });
            }
        }
        Capture(assignment.getRawTimephasedActualRegularWork(), 2);
        Capture(assignment.getRawTimephasedRemainingRegularWork(), 1);
    }
    if (intervals.Count == 0) throw new InvalidDataException("The independent reader supplied no raw work intervals.");
    if (hash != Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(path)))) throw new IOException("Input changed during export.");
    using var stream = File.Open(args[2], FileMode.CreateNew, FileAccess.Write);
    JsonSerializer.Serialize(stream, new { hash, reader = typeof(UniversalProjectReader).Assembly.FullName, intervals });
    Console.WriteLine("Raw work intervals=" + intervals.Count);
    return 0;
}
if (args.Length == 3 && args[0] == "batch-mspdi") {
    string directory = Path.GetFullPath(args[1]);
    var inputs = Directory.GetFiles(directory, args[2]).Where(p => new[] { ".mpp", ".mpt", ".mpx" }.Contains(Path.GetExtension(p).ToLowerInvariant())).OrderBy(p => p).ToArray();
    string reportPath = Path.Combine(directory, "independent-batch.json");
    if (File.Exists(reportPath) || inputs.Any(p => File.Exists(Path.ChangeExtension(p, ".xml")))) throw new IOException("Independent batch outputs must not already exist.");
    if (inputs.Length == 0) throw new InvalidDataException("No MPP, MPT or MPX inputs matched.");
    static string Digest(string path) {
        using var stream = File.OpenRead(path);
        return Convert.ToHexString(SHA256.HashData(stream));
    }
    var results = new List<object>(); int failures = 0;
    foreach (string file in inputs) {
        try {
            string inputHash = Digest(file);
            var project = new UniversalProjectReader().Read(file);
            new UniversalProjectWriter(FileFormat.MSPDI).Write(project, Path.ChangeExtension(file, ".xml"));
            if (Digest(file) != inputHash) throw new IOException("Input changed during export.");
            results.Add(new { file = Path.GetFileName(file), passed = true, inputHash,
                exportHash = Digest(Path.ChangeExtension(file, ".xml")), reader = typeof(UniversalProjectReader).Assembly.FullName });
        } catch (Exception error) { failures++; results.Add(new { file = Path.GetFileName(file), passed = false, error = error.Message }); }
    }
    File.WriteAllText(reportPath, JsonSerializer.Serialize(results, new JsonSerializerOptions { WriteIndented = true }));
    Console.WriteLine("Independent MSPDI exports=" + inputs.Length + " failures=" + failures);
    return failures == 0 ? 0 : 1;
}
if (args.Length != 3) {
    Console.Error.WriteLine("Usage: <input-file> <new-output-file> <MSPDI|MPX|JSON>");
    return 2;
}
string input = Path.GetFullPath(args[0]), output = Path.GetFullPath(args[1]);
if (File.Exists(output)) throw new IOException("Choose a new output file.");
var format = args[2] switch {
    "MSPDI" => FileFormat.MSPDI,
    "MPX" => FileFormat.MPX,
    "JSON" => FileFormat.JSON,
    _ => throw new ArgumentException("Choose MSPDI, MPX, or JSON.")
};
try {
    var project = new UniversalProjectReader().Read(input);
    new UniversalProjectWriter(format).Write(project, output);
    Console.WriteLine("Independent reader accepted " + Path.GetFileName(input) + "; wrote " + Path.GetFileName(output));
    return 0;
} catch (Exception error) {
    if (error is java.lang.Throwable throwable) throwable.printStackTrace();
    else Console.Error.WriteLine(error);
    return 1;
}
