#:project ../../Sources/OfficeIMO.Word.Pdf/OfficeIMO.Word.Pdf.csproj
#:property TargetFramework=net10.0
#:property Nullable=enable
#:property ImplicitUsings=enable
#:property PublishAot=false

// Converts every .docx of a corpus to PDF with WordDocument.Load + SaveAsPdf and reports the
// documents that fail. Opt-in evidence only, never part of CI.
//
//   dotnet run Build/WordPdfCorpus/Convert-WordPdfCorpus.cs -- <folder | list file> [--out <pdf folder>] [--report <json>]
//
// A list file holds one .docx path per line; a tab-separated "name<TAB>path" line names the output
// PDF. Failures are grouped by exception type and message (digits folded) so one cause shows once.

using System.Diagnostics;
using System.Text.Json;
using System.Text.RegularExpressions;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;

if (args.Length == 0) {
    Console.Error.WriteLine("Usage: Convert-WordPdfCorpus.cs <folder | list file> [--out <pdf folder>] [--report <json>]");
    return 2;
}

string? outputFolder = null, reportPath = null;
for (int i = 1; i < args.Length; i++) {
    if (args[i] is not ("--out" or "--report") || i + 1 >= args.Length) {
        Console.Error.WriteLine($"Unknown option or missing value: {args[i]}");
        return 2;
    }
    if (args[i] == "--out") outputFolder = args[++i];
    else reportPath = args[++i];
}

var inputs = new List<(string Name, string Path)>();
if (Directory.Exists(args[0])) {
    foreach (string path in Directory.EnumerateFiles(args[0], "*.docx", SearchOption.AllDirectories).OrderBy(p => p, StringComparer.Ordinal)) {
        inputs.Add((Path.GetFileNameWithoutExtension(path), path));
    }
} else {
    foreach (string line in File.ReadLines(args[0])) {
        if (string.IsNullOrWhiteSpace(line)) continue;
        string[] parts = line.Split('\t');
        inputs.Add(parts.Length > 1 ? (parts[0], parts[1]) : (Path.GetFileNameWithoutExtension(parts[0]), parts[0]));
    }
}

if (outputFolder != null) {
    // Same-named documents in different folders would overwrite each other's PDF.
    string? duplicate = inputs.GroupBy(input => Path.GetFullPath(Path.Combine(outputFolder, input.Name + ".pdf")),
            OperatingSystem.IsLinux() ? StringComparer.Ordinal : StringComparer.OrdinalIgnoreCase)
        .FirstOrDefault(group => group.Count() > 1)?.Key;
    if (duplicate != null) {
        Console.Error.WriteLine($"Two inputs would write the same PDF '{duplicate}'; name them apart in a list file.");
        return 2;
    }
    Directory.CreateDirectory(outputFolder);
}

var failures = new List<Dictionary<string, string>>();
var total = Stopwatch.StartNew();
int converted = 0;
foreach (var (name, path) in inputs) {
    string stage = "load";
    try {
        using WordDocument document = WordDocument.Load(path);
        stage = "pdf";
        using var output = new MemoryStream();
        document.SaveAsPdf(output);
        if (outputFolder != null) File.WriteAllBytes(Path.Combine(outputFolder, name + ".pdf"), output.ToArray());
        converted++;
    } catch (Exception exception) {
        failures.Add(new Dictionary<string, string> {
            ["doc"] = name,
            ["stage"] = stage,
            ["error"] = exception.GetType().Name + ": " + exception.Message,
        });
        Console.WriteLine($"FAIL {name} [{stage}] {exception.GetType().Name}: {exception.Message}");
    }
}

Console.WriteLine();
Console.WriteLine($"{converted}/{inputs.Count} converted, {failures.Count} failed, {total.Elapsed.TotalSeconds:0} s");
foreach (var group in failures.GroupBy(f => Regex.Replace(f["error"], @"\d+", "#")).OrderByDescending(g => g.Count())) {
    Console.WriteLine($"{group.Count(),5}  {group.Key}");
}

if (reportPath != null) {
    File.WriteAllText(reportPath, JsonSerializer.Serialize(failures, new JsonSerializerOptions { WriteIndented = true }));
}

return failures.Count == 0 ? 0 : 1;
