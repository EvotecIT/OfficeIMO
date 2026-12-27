// Compiles the C# code blocks in the website documentation and the READMEs it is given against the current source,
// and runs the ones whose result is pictured on the page. A .cs file is one complete program: it always runs and
// writes a PDF named after itself.
// Build/Test-DocsCodeExamples.ps1 generates the project that references the engines and runs this.
using System.Globalization;
using System.Reflection;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using Microsoft.CodeAnalysis;
using Microsoft.CodeAnalysis.CSharp;
using Microsoft.CodeAnalysis.Diagnostics;

if (args.Length < 2) {
    Console.Error.WriteLine("Usage: DocsExamples <output-folder> <docs-folder-or-file> [<docs-folder-or-file> ...]");
    return 2;
}

string outputRoot = Path.GetFullPath(args[0]);
string currentDirectory = Directory.GetCurrentDirectory();
string inputs = Path.Combine(currentDirectory, "Build", "DocsExamples", "Inputs");

// Samples run with one culture, so a picture does not depend on the machine that made it.
CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("en-US");

string[] implicitUsings = [
    "System", "System.Collections.Generic", "System.IO", "System.Linq",
    "System.Net.Http", "System.Threading", "System.Threading.Tasks"
];
SyntaxTree globalUsings = CSharpSyntaxTree.ParseText(
    string.Concat(implicitUsings.Select(ns => $"global using global::{ns};\n")),
    new CSharpParseOptions(LanguageVersion.Preview), path: "GlobalUsings.g.cs");

List<MetadataReference> references = LoadReferences();
// Source generators (OfficeIMO.Yaml/Toml serializer contexts) run the way they would in a consuming project.
ISourceGenerator[] generators = Directory.EnumerateFiles(AppContext.BaseDirectory, "*.SourceGeneration.dll")
    .SelectMany(path => new AnalyzerFileReference(path, new GeneratorLoader()).GetGenerators(LanguageNames.CSharp))
    .ToArray();
var parseOptions = new CSharpParseOptions(LanguageVersion.Preview);
int blocks = 0, skipped = 0, failed = 0, pictured = 0;

foreach (string root in args.Skip(1)) {
    string[] files = File.Exists(root) ? [root] : Directory.EnumerateFiles(root, "*", SearchOption.AllDirectories)
        .Where(path => path.EndsWith(".md", StringComparison.Ordinal) || path.EndsWith(".cs", StringComparison.Ordinal)).Order(StringComparer.Ordinal).ToArray();
    foreach (string file in files) {
        foreach (CodeBlock block in file.EndsWith(".cs", StringComparison.Ordinal) ? [ReadProgram(file)] : ExtractBlocks(file)) {
            if (block.Skip) {
                skipped++;
                continue;
            }

            blocks++;
            using var assembly = new MemoryStream();
            IReadOnlyList<Diagnostic> errors = Compile(block, references, generators, globalUsings, parseOptions, assembly);
            if (errors.Count == 0) {
                if (block.Picture is null) continue;
                pictured++;
                string? problem = Run(block, block.Picture, assembly.ToArray(), outputRoot, inputs);
                if (problem is null) continue;
                failed++;
                Console.WriteLine($"{Path.GetRelativePath(currentDirectory, file)}:{block.FirstLine}: {problem}");
                continue;
            }

            failed++;
            foreach (Diagnostic error in errors.Take(5)) {
                int line = block.FirstLine + error.Location.GetLineSpan().StartLinePosition.Line;
                Console.WriteLine($"{Path.GetRelativePath(Directory.GetCurrentDirectory(), file)}:{line}: {error.Id} {error.GetMessage(CultureInfo.InvariantCulture)}");
            }
        }
    }
}

Console.WriteLine($"Compiled {blocks} C# blocks: {blocks - failed} passed, {failed} failed, {skipped} skipped by marker, {pictured} run for their picture.");
return failed == 0 ? 0 : 1;

static IReadOnlyList<Diagnostic> Compile(CodeBlock block, List<MetadataReference> references, ISourceGenerator[] generators, SyntaxTree globalUsings, CSharpParseOptions parseOptions, Stream output) {
    SyntaxTree tree = CSharpSyntaxTree.ParseText(block.Code, parseOptions, path: block.File);
    bool hasTopLevelStatements = tree.GetCompilationUnitRoot().Members.OfType<Microsoft.CodeAnalysis.CSharp.Syntax.GlobalStatementSyntax>().Any();
    var options = new CSharpCompilationOptions(
        hasTopLevelStatements ? OutputKind.ConsoleApplication : OutputKind.DynamicallyLinkedLibrary,
        nullableContextOptions: NullableContextOptions.Enable,
        allowUnsafe: false);
    Compilation compilation = CSharpCompilation.Create("DocsExample", [globalUsings, tree], references, options);
    if (generators.Length > 0) {
        CSharpGeneratorDriver.Create(generators, parseOptions: parseOptions)
            .RunGeneratorsAndUpdateCompilation(compilation, out compilation, out _);
    }
    var result = compilation.Emit(output);
    return result.Diagnostics.Where(d => d.Severity == DiagnosticSeverity.Error).ToList();
}

// Runs a sample in a folder of its own, next to the input files it names, and checks that it wrote the pictured file.
static string? Run(CodeBlock block, Picture picture, byte[] assembly, string outputRoot, string inputs) {
    string folder = Path.Combine(outputRoot, picture.Id);
    if (Directory.Exists(folder)) Directory.Delete(folder, recursive: true);
    Directory.CreateDirectory(folder);
    foreach (string input in Directory.EnumerateFiles(inputs)) File.Copy(input, Path.Combine(folder, Path.GetFileName(input)));

    string previous = Directory.GetCurrentDirectory();
    TextWriter console = Console.Out;
    Directory.SetCurrentDirectory(folder);
    Console.SetOut(TextWriter.Null);
    try {
        MethodInfo entry = Assembly.Load(assembly).EntryPoint ?? throw new InvalidOperationException("The sample has no statements to run.");
        object? result = entry.Invoke(null, entry.GetParameters().Length == 0 ? null : [Array.Empty<string>()]);
        (result as Task)?.GetAwaiter().GetResult();
        if (!File.Exists(picture.File)) return $"The sample did not write {picture.File}.";
        // Update-DocsPictures.ps1 compares this with the page before it renders the document.
        byte[] code = Encoding.UTF8.GetBytes(block.Code.ReplaceLineEndings("\n"));
        File.WriteAllText("sample.sha256", Convert.ToHexString(SHA256.HashData(code)).ToLowerInvariant());
        return null;
    } catch (TargetInvocationException exception) {
        return $"The sample failed: {exception.InnerException?.Message}";
    } finally {
        Console.SetOut(console);
        Directory.SetCurrentDirectory(previous);
    }
}

static List<MetadataReference> LoadReferences() {
    var paths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
    if (AppContext.GetData("TRUSTED_PLATFORM_ASSEMBLIES") is string tpa) {
        foreach (string path in tpa.Split(Path.PathSeparator)) paths.Add(path);
    }
    string baseDirectory = AppContext.BaseDirectory;
    foreach (string path in Directory.EnumerateFiles(baseDirectory, "*.dll")) {
        if (IsManagedAssembly(path) && !path.EndsWith(".SourceGeneration.dll", StringComparison.OrdinalIgnoreCase)) paths.Add(path);
    }
    // One reference per simple name keeps duplicate framework copies from causing ambiguities.
    return paths
        .GroupBy(p => Path.GetFileNameWithoutExtension(p), StringComparer.OrdinalIgnoreCase)
        .Select(g => (MetadataReference)MetadataReference.CreateFromFile(g.First()))
        .ToList();
}

static bool IsManagedAssembly(string path) {
    try {
        AssemblyName.GetAssemblyName(path);
        return true;
    } catch (BadImageFormatException) {
        return false;
    }
}

static CodeBlock ReadProgram(string file) {
    string name = Path.GetFileNameWithoutExtension(file);
    return new CodeBlock(file, 1, File.ReadAllText(file), false, new Picture(name, name + ".pdf"));
}

static IEnumerable<CodeBlock> ExtractBlocks(string file) {
    string[] lines = File.ReadAllLines(file);
    bool skipNext = false;
    Picture? picture = null;
    for (int i = 0; i < lines.Length; i++) {
        string trimmed = lines[i].Trim();
        if (trimmed.StartsWith("<!--", StringComparison.Ordinal) && trimmed.Contains("docs-check: skip", StringComparison.Ordinal)) {
            skipNext = true;
            continue;
        }

        Match marker = Regex.Match(trimmed, @"^<!--\s*docs-picture:\s*(?<id>[a-z0-9-]+)\s+(?<file>[\w.-]+)\s*-->$");
        if (marker.Success) {
            picture = new Picture(marker.Groups["id"].Value, marker.Groups["file"].Value);
            continue;
        }

        Match fence = Regex.Match(lines[i], @"^(\s*)(`{3,}|~{3,})\s*(csharp|cs|c#)\s*$", RegexOptions.IgnoreCase);
        if (!fence.Success) {
            if (trimmed.Length > 0 && !trimmed.StartsWith("```", StringComparison.Ordinal)) skipNext = skipNext && trimmed.StartsWith("<!--", StringComparison.Ordinal);
            if (trimmed.Length > 0) picture = null;
            continue;
        }

        string fenceMarker = fence.Groups[2].Value;
        var code = new StringBuilder();
        int start = i + 2;
        for (i++; i < lines.Length && !lines[i].TrimStart().StartsWith(fenceMarker, StringComparison.Ordinal); i++) {
            code.AppendLine(lines[i]);
        }
        yield return new CodeBlock(file, start, code.ToString(), skipNext, picture);
        skipNext = false;
        picture = null;
    }
}

internal sealed class GeneratorLoader : IAnalyzerAssemblyLoader {
    public void AddDependencyLocation(string fullPath) { }
    public Assembly LoadFromPath(string fullPath) => Assembly.LoadFrom(fullPath);
}

internal sealed record CodeBlock(string File, int FirstLine, string Code, bool Skip, Picture? Picture);

internal sealed record Picture(string Id, string File);
