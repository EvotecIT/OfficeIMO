using System.Diagnostics;
using System.Globalization;
using System.Text.Json;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;

// Produces OfficeIMO output for an external benchmark that scores it against Microsoft Word's own results.
//
//   pdf <list> <output folder> <report folder> [timeout seconds]
//       Converts each DOCX to PDF the way the Word.Pdf README shows (Load, then SaveAsPdf with defaults).
//   accept <list> <output folder> <report folder> [timeout seconds]
//   reject <list> <output folder> <report folder> [timeout seconds]
//       Accepts or rejects every tracked change and saves the DOCX, to compare with Word's Accept All / Reject All.
//   redline <list> <output folder> <report folder> [timeout seconds]
//       Writes a tracked-change DOCX for each base/next pair with WordDocumentComparer.Compare, to compare with
//       Word's own Compare of the same pair.
//
// Each list line is "<name>\t<docx>", or "<name>\t<base docx>\t<next docx>" for redline; the output is <name>.pdf or
// <name>.docx. Output already present is kept, so an interrupted run resumes. Each document gets its own timeout; one
// that runs past it is recorded as a failure and left running in the background. generate_failures.json and
// generate_timings.json (seconds) go to the report folder.
if (args.Length is < 4 or > 5) return Usage();
Action<string[], string>? produce = args[0] switch {
    "pdf" => (input, destination) => {
        using WordDocument document = WordDocument.Load(input[0]);
        document.SaveAsPdf(destination);
    },
    "accept" => (input, destination) => {
        using WordDocument document = WordDocument.Load(input[0]);
        document.AcceptRevisions();
        document.Save(destination);
    },
    "reject" => (input, destination) => {
        using WordDocument document = WordDocument.Load(input[0]);
        document.RejectRevisions();
        document.Save(destination);
    },
    "redline" => (input, destination) => WordDocumentComparer.Compare(input[0], input[1], destination),
    _ => null
};
if (produce is null) return Usage();

int inputs = args[0] == "redline" ? 2 : 1;
string extension = args[0] == "pdf" ? ".pdf" : ".docx";
string outputFolder = Directory.CreateDirectory(args[2]).FullName;
string reportFolder = Directory.CreateDirectory(args[3]).FullName;
var timeout = TimeSpan.FromSeconds(args.Length == 5 ? int.Parse(args[4], CultureInfo.InvariantCulture) : 180);

var failures = new List<Dictionary<string, string>>();
var timings = new Dictionary<string, double>(StringComparer.Ordinal);
int processed = 0;
foreach (string line in File.ReadLines(args[1])) {
    string[] fields = line.Split('\t');
    if (fields.Length != inputs + 1) continue;
    string name = fields[0];
    string destination = Path.Combine(outputFolder, name + extension);
    if (File.Exists(destination)) continue;

    // Written under a temporary name with the same extension, so a half-written file never counts as output.
    string temporary = Path.Combine(outputFolder, ".partial-" + name + extension);
    var stopwatch = Stopwatch.StartNew();
    Task work = Task.Run(() => produce(fields[1..], temporary));
    try {
        if (!work.Wait(timeout)) {
            failures.Add(Failure(name, $"timeout after {timeout.TotalSeconds:0} s"));
            continue;
        }
        if (!File.Exists(temporary) || new FileInfo(temporary).Length == 0) throw new IOException("No output was written.");
        File.Move(temporary, destination, overwrite: true);
        timings[name] = stopwatch.Elapsed.TotalSeconds;
    } catch (Exception exception) {
        Exception cause = exception is AggregateException aggregate && aggregate.InnerException is not null ? aggregate.InnerException : exception;
        string message = $"{cause.GetType().Name}: {cause.Message}".ReplaceLineEndings(" ");
        failures.Add(Failure(name, message.Length > 600 ? message[..600] : message));
        File.Delete(temporary);
    } finally {
        if (++processed % 100 == 0) Console.WriteLine($"{processed} processed, {failures.Count} failed");
    }
}

var json = new JsonSerializerOptions { WriteIndented = true };
File.WriteAllText(Path.Combine(reportFolder, "generate_failures.json"), JsonSerializer.Serialize(failures, json));
File.WriteAllText(Path.Combine(reportFolder, "generate_timings.json"), JsonSerializer.Serialize(timings, json));
Console.WriteLine($"{timings.Count} written, {failures.Count} failed.");
// Work that timed out must not keep the process alive.
Environment.Exit(0);
return 0;

static int Usage() {
    Console.Error.WriteLine("Usage: <pdf|accept|reject|redline> <list> <output folder> <report folder> [timeout seconds]");
    return 2;
}

static Dictionary<string, string> Failure(string name, string error) => new() { ["doc"] = name, ["stage"] = "generate", ["error"] = error };
