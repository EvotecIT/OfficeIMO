using System.Diagnostics;
using System.Security.Cryptography;
using System.Text.Json;
using System.Xml.Linq;
using OfficeIMO.Drawing;

namespace OfficeIMO.Access.Verification;

internal static class SalesPdfComparison {
    private static readonly string[] Views = { "Invoice", "Invoice-1", "Invoice-2", "Invoice-3", "MonthlySales", "CustomerDirectory", "SalesCover" };

    internal static void Compare(string sales, string rendered, string output) {
        if (Directory.Exists(output)) throw new IOException("Use a fresh comparison directory.");
        string native = Path.Combine(sales, "native");
        using var exports = JsonDocument.Parse(File.ReadAllText(Path.Combine(native, "native.json")));
        using var candidates = JsonDocument.Parse(File.ReadAllText(Path.Combine(rendered, "render.json")));
        using var applications = JsonDocument.Parse(File.ReadAllText(Path.Combine(sales, "sales.json")));
        using var print = JsonDocument.Parse(File.ReadAllText(Path.Combine(sales, "print.json")));
        if (exports.RootElement.GetProperty("AutomationSecurity").GetInt32() != 3 ||
            exports.RootElement.GetProperty("Culture").GetString() != "pl-PL" ||
            candidates.RootElement.GetProperty("culture").GetString() != "pl-PL")
            throw new InvalidDataException("Expected disabled active content and Polish regional formatting.");
        var sources = applications.RootElement.EnumerateArray().ToDictionary(r => r.GetProperty("File").GetString()!);
        var copies = print.RootElement.EnumerateArray().ToDictionary(r => r.GetProperty("File").GetString()!);
        var expected = exports.RootElement.GetProperty("Reports").EnumerateArray()
            .ToDictionary(r => (r.GetProperty("File").GetString()!, r.GetProperty("View").GetString()!));
        var actual = candidates.RootElement.GetProperty("results").EnumerateArray()
            .ToDictionary(r => r.GetProperty("outputName").GetString()!);
        if (expected.Count != 28 || actual.Count != 28 || sources.Count != 4 || copies.Count != 4)
            throw new InvalidDataException("Expected seven Sales views per database.");
        Directory.CreateDirectory(output);
        var results = new List<object>();
        int failures = 0;
        foreach (string file in new[] { "Sales.mdb", "Sales.accdb", "EditedSales.mdb", "EditedSales.accdb" }) {
            if (!sources.TryGetValue(file, out var application) || !copies.TryGetValue(file, out var printCopy))
                throw new InvalidDataException($"Missing Sales database {file}.");
            string source = CheckHash(Path.Combine(sales, "applications", file), application, "Sha256");
            string copy = CheckHash(Path.Combine(sales, "applications", "print", file), printCopy, "Sha256");
            foreach (string view in Views) {
                string name = file + "-" + view;
                if (!expected.TryGetValue((file, view), out var before) || !actual.TryGetValue(name, out var after))
                    throw new InvalidDataException($"Missing Sales view {name}.");
                string drawing = name + ".svg";
                if (!File.ReadAllBytes(Path.Combine(sales, "applications", drawing)).AsSpan().SequenceEqual(
                    File.ReadAllBytes(Path.Combine(sales, "applications", "print", drawing))))
                    throw new InvalidDataException($"Changed print drawing for {name}.");
                if (before.GetProperty("SourceSha256").GetString() != copy ||
                    after.GetProperty("database").GetString() != file || after.GetProperty("databaseSha256").GetString() != source ||
                    after.GetProperty("report").GetString() != view.Split('-')[0])
                    throw new InvalidDataException($"Changed Sales inputs for {name}.");
                string reference = Path.Combine(native, name + ".pdf");
                string candidate = Path.Combine(rendered, name + ".pdf");
                string nativeHash = CheckHash(reference, before, "PdfSha256");
                string candidateHash = CheckHash(candidate, after, "pdfSha256");
                try {
                    var measurements = ComparePage(reference, candidate, Path.Combine(output, name));
                    results.Add(new { name, source, copy, nativeHash, candidateHash, measurements });
                } catch (InvalidDataException ex) {
                    failures++;
                    results.Add(new { name, source, copy, nativeHash, candidateHash, difference = ex.Message });
                }
            }
        }
        string report = failures == 0 ? "comparison.json" : "differences.json";
        File.WriteAllText(Path.Combine(output, report), JsonSerializer.Serialize(results, new JsonSerializerOptions { WriteIndented = true }));
        if (failures != 0) throw new InvalidDataException($"{failures} Sales PDF comparisons failed. See {Path.Combine(output, report)}.");
    }

    private static string CheckHash(string path, JsonElement entry, string property) {
        using var input = File.OpenRead(path);
        string hash = Convert.ToHexString(SHA256.HashData(input));
        if (hash != entry.GetProperty(property).GetString()) throw new InvalidDataException($"Changed file {path}.");
        return hash;
    }

    private static void Run(string program, params string[] arguments) {
        var start = new ProcessStartInfo(program) { UseShellExecute = false, CreateNoWindow = true };
        foreach (string argument in arguments) start.ArgumentList.Add(argument);
        using var process = Process.Start(start) ?? throw new InvalidOperationException($"Cannot start {program}.");
        process.WaitForExit();
        if (process.ExitCode != 0) throw new InvalidDataException($"{program} failed for {arguments[^2]}.");
    }

    private static XElement ReadPage(string pdf, string prefix, string producer) {
        Run("pdftotext", "-raw", "-bbox", Path.GetFullPath(pdf), prefix + ".xml");
        var doc = XDocument.Load(prefix + ".xml");
        var actual = doc.Descendants().Where(e => e.Name.LocalName == "meta" && (string?)e.Attribute("name") == "Producer")
            .Select(e => (string?)e.Attribute("content")).ToArray();
        if (actual.Length != 1 || actual[0]?.Contains(producer, StringComparison.Ordinal) != true)
            throw new InvalidDataException($"Expected {producer} output in {pdf}.");
        var pages = doc.Descendants().Where(e => e.Name.LocalName == "page").ToArray();
        if (pages.Length != 1 || !(Math.Abs((double)pages[0].Attribute("width")! - 595.4) <= 0.5) ||
            !(Math.Abs((double)pages[0].Attribute("height")! - 842) <= 0.5))
            throw new InvalidDataException($"Expected one portrait A4 page in {pdf}.");
        return pages[0];
    }

    private static object ComparePage(string reference, string candidate, string prefix) {
        string left = Path.GetFullPath(prefix) + ".native";
        string right = Path.GetFullPath(prefix) + ".candidate";
        var before = ReadPage(reference, left, "Microsoft® Access");
        var after = ReadPage(candidate, right, "OfficeIMO.Pdf");
        var expected = before.Descendants().Where(e => e.Name.LocalName == "word").ToArray();
        var actual = after.Descendants().Where(e => e.Name.LocalName == "word").ToArray();
        if (expected.Length == 0 || expected.Length != actual.Length)
            throw new InvalidDataException($"Word count differs for {prefix}.");
        double maxEdgePoints = 0;
        for (int i = 0; i < expected.Length; i++) {
            if (expected[i].Value != actual[i].Value) throw new InvalidDataException($"Word {i + 1} differs for {prefix}.");
            foreach (string edge in new[] { "xMin", "xMax", "yMin", "yMax" }) {
                double delta = Math.Abs((double)expected[i].Attribute(edge)! - (double)actual[i].Attribute(edge)!);
                if (!(delta <= 0.5)) throw new InvalidDataException($"Word {i + 1} {edge} differs by {delta} pt for {prefix}.");
                maxEdgePoints = Math.Max(maxEdgePoints, delta);
            }
        }
        var a = Raster(reference, left);
        var b = Raster(candidate, right);
        int referenceInk = CheckInk(a, b, left);
        int candidateInk = CheckInk(b, a, right);
        if (Math.Abs((double)candidateInk / referenceInk - 1) > 0.10)
            throw new InvalidDataException($"Ink coverage differs by more than ten percent for {prefix}.");
        return new { words = expected.Length, maxEdgePoints, referenceInk, candidateInk };
    }

    private static OfficeRasterImage Raster(string path, string prefix) {
        Run("pdftoppm", "-singlefile", "-png", "-r", "144", Path.GetFullPath(path), prefix);
        return OfficeRasterImageDecoder.Decode(File.ReadAllBytes(prefix + ".png"));
    }

    // Test both directions. Allow one point of raster alignment and antialiasing at edges.
    // Compare chromatic ink separately so a black substitute cannot pass as a logo.
    private static int CheckInk(OfficeRasterImage a, OfficeRasterImage b, string name) {
        int count = 0;
        for (int y = 0; y < a.Height; y++) {
            for (int x = 0; x < a.Width; x++) {
                var pixel = a.GetPixel(x, y);
                if (Math.Min(pixel.R, Math.Min(pixel.G, pixel.B)) > 160) continue;
                count++;
                if (!Near(x, y, pixel)) throw new InvalidDataException($"Unmatched ink at ({x},{y}) in {name}.");
            }
        }
        if (count == 0) throw new InvalidDataException($"Blank page in {name}.");
        return count;

        bool Near(int x, int y, OfficeColor pixel) {
            for (int j = Math.Max(0, y - 2); j <= Math.Min(y + 2, b.Height - 1); j++)
                for (int i = Math.Max(0, x - 2); i <= Math.Min(x + 2, b.Width - 1); i++) {
                    var other = b.GetPixel(i, j);
                    if (Math.Min(other.R, Math.Min(other.G, other.B)) > 220) continue;
                    if (Math.Abs((pixel.R - pixel.G) - (other.R - other.G)) <= 48 &&
                        Math.Abs((pixel.B - pixel.G) - (other.B - other.G)) <= 48) return true;
                }
            return false;
        }
    }
}
