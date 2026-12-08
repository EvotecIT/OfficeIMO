using System.Diagnostics;
using System.Globalization;
using System.Reflection;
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
// <name>.docx. Output already present is kept, so an interrupted run resumes, and the timings recorded for it are kept.
// Each document is converted in its own worker process (this program with "worker <mode> <destination> <inputs>"), so
// one that runs past its timeout is killed and recorded as a failure before the next document starts.
// generate_failures.json and generate_timings.json (seconds) go to the report folder and are updated after every
// document.
if (args.Length > 0 && args[0] == "worker") return RunWorker(args[1..]);
if (args.Length is < 4 or > 5 || Producer(args[0]) is null) return Usage();

string mode = args[0];
int inputs = mode == "redline" ? 2 : 1;
string extension = mode == "pdf" ? ".pdf" : ".docx";
string outputFolder = Directory.CreateDirectory(args[2]).FullName;
string reportFolder = Directory.CreateDirectory(args[3]).FullName;
var timeout = TimeSpan.FromSeconds(args.Length == 5 ? int.Parse(args[4], CultureInfo.InvariantCulture) : 180);
string failuresPath = Path.Combine(reportFolder, "generate_failures.json");
string timingsPath = Path.Combine(reportFolder, "generate_timings.json");

var failures = new List<Dictionary<string, string>>();
var timings = new Dictionary<string, double>(StringComparer.Ordinal);
if (File.Exists(timingsPath)) {
    // A resumed run keeps the timings of outputs it retains; anything regenerated gets a new entry below.
    foreach (var (name, seconds) in JsonSerializer.Deserialize<Dictionary<string, double>>(File.ReadAllText(timingsPath)) ?? []) {
        if (File.Exists(Path.Combine(outputFolder, name + extension))) timings[name] = seconds;
    }
}

int processed = 0;
foreach (string line in File.ReadLines(args[1])) {
    string[] fields = line.Split('\t');
    if (fields.Length != inputs + 1) continue;
    string name = fields[0];
    string destination = Path.Combine(outputFolder, name + extension);
    if (File.Exists(destination)) continue;
    timings.Remove(name);

    // Written under a temporary name with the same extension, so a half-written file never counts as output.
    string temporary = Path.Combine(outputFolder, ".partial-" + name + extension);
    try {
        var stopwatch = Stopwatch.StartNew();
        string? error = RunInWorker(mode, temporary, fields[1..], timeout);
        if (error is not null) throw new BenchmarkFailure(error);
        if (!File.Exists(temporary) || new FileInfo(temporary).Length == 0) throw new IOException("No output was written.");
        File.Move(temporary, destination, overwrite: true);
        timings[name] = stopwatch.Elapsed.TotalSeconds;
    } catch (Exception exception) {
        string message = exception is BenchmarkFailure ? exception.Message : $"{exception.GetType().Name}: {exception.Message}";
        message = message.ReplaceLineEndings(" ");
        failures.Add(Failure(name, message.Length > 600 ? message[..600] : message));
        File.Delete(temporary);
    } finally {
        WriteReports();
        if (++processed % 100 == 0) Console.WriteLine($"{processed} processed, {failures.Count} failed");
    }
}

WriteReports();
Console.WriteLine($"{timings.Count} written, {failures.Count} failed.");
return 0;

void WriteReports() {
    WriteJson(failuresPath, failures);
    WriteJson(timingsPath, timings);
}

static void WriteJson<T>(string path, T value) {
    string temporary = path + ".tmp";
    File.WriteAllText(temporary, JsonSerializer.Serialize(value, new JsonSerializerOptions { WriteIndented = true }));
    File.Move(temporary, path, overwrite: true);
}

// Runs one conversion in a child process and returns null on success or the failure message. A worker that runs past
// the timeout is killed with its process tree, so it cannot take CPU or memory from the documents after it.
static string? RunInWorker(string mode, string destination, string[] inputs, TimeSpan timeout) {
    var start = new ProcessStartInfo {
        RedirectStandardError = true,
        RedirectStandardOutput = true,
        UseShellExecute = false
    };
    string host = Environment.ProcessPath ?? throw new InvalidOperationException("The process path is unknown.");
    start.FileName = host;
    // Under "dotnet <dll>" the host is dotnet itself, so the entry assembly goes first.
    if (Path.GetFileNameWithoutExtension(host).Equals("dotnet", StringComparison.OrdinalIgnoreCase)) {
        start.ArgumentList.Add(Assembly.GetEntryAssembly()?.Location ?? throw new InvalidOperationException("The entry assembly is unknown."));
    }
    foreach (string argument in (string[])["worker", mode, destination, .. inputs]) start.ArgumentList.Add(argument);

    using Process worker = Process.Start(start) ?? throw new InvalidOperationException("The worker process did not start.");
    Task<string> errors = worker.StandardError.ReadToEndAsync();
    Task<string> output = worker.StandardOutput.ReadToEndAsync();
    if (!worker.WaitForExit(timeout)) {
        try { worker.Kill(entireProcessTree: true); } catch (InvalidOperationException) { /* It exited just now. */ }
        worker.WaitForExit();
        return $"timeout after {timeout.TotalSeconds:0} s";
    }
    worker.WaitForExit();
    if (worker.ExitCode == 0) return null;
    string message = errors.Result.Trim();
    if (message.Length == 0) message = output.Result.Trim();
    return message.Length > 0 ? message : $"The worker exited with code {worker.ExitCode}.";
}

// worker <mode> <destination> <inputs...>: converts one document and reports a failure on standard error.
static int RunWorker(string[] arguments) {
    Action<string[], string>? produce = arguments.Length >= 3 ? Producer(arguments[0]) : null;
    if (produce is null) return Usage();
    try {
        produce(arguments[2..], arguments[1]);
        return 0;
    } catch (Exception exception) {
        Console.Error.WriteLine($"{exception.GetType().Name}: {exception.Message}");
        return 1;
    }
}

static Action<string[], string>? Producer(string mode) => mode switch {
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

static int Usage() {
    Console.Error.WriteLine("Usage: <pdf|accept|reject|redline> <list> <output folder> <report folder> [timeout seconds]");
    return 2;
}

static Dictionary<string, string> Failure(string name, string error) => new() { ["doc"] = name, ["stage"] = "generate", ["error"] = error };

sealed class BenchmarkFailure(string message) : Exception(message);
