using System.Diagnostics;
using System.Security.Cryptography;
using System.Text.Json;
using System.Xml.Linq;
using OfficeIMO.Drawing;

namespace OfficeIMO.Access.Verification;

internal static class SalesPdfComparison {
    private static readonly string[] Views = { "Invoice", "Invoice-1", "Invoice-2", "Invoice-3", "MonthlySales", "CustomerDirectory", "SalesCover" };

    internal static void Compare(string sales, string rendered, string output, bool independentReference) {
        if (Directory.Exists(output)) throw new IOException("Use a fresh comparison directory.");
        string root = independentReference ? Path.Combine(sales, "reference") : sales;
        string native = Path.Combine(root, "native");
        string databases = independentReference ? Path.Combine(root, "databases") : Path.Combine(sales, "applications", "print");
        using var exports = JsonDocument.Parse(File.ReadAllText(Path.Combine(native, "native.json")));
        using var candidates = JsonDocument.Parse(File.ReadAllText(Path.Combine(rendered, "render.json")));
        using var applications = JsonDocument.Parse(File.ReadAllText(Path.Combine(sales, "sales.json")));
        using var print = JsonDocument.Parse(File.ReadAllText(independentReference
            ? Path.Combine(databases, "results.json") : Path.Combine(sales, "print.json")));
        var inventory = print.RootElement;
        if (independentReference) {
            if (inventory.GetProperty("AutomationSecurity").GetInt32() != 3)
                throw new InvalidDataException("Expected disabled active content during reference import.");
            inventory = inventory.GetProperty("Files");
        }
        if (exports.RootElement.GetProperty("AutomationSecurity").GetInt32() != 3 ||
            exports.RootElement.GetProperty("Culture").GetString() != "pl-PL" ||
            candidates.RootElement.GetProperty("culture").GetString() != "pl-PL")
            throw new InvalidDataException("Expected disabled active content and Polish regional formatting.");
        var sources = applications.RootElement.EnumerateArray().ToDictionary(r => r.GetProperty("File").GetString()!);
        var copies = inventory.EnumerateArray().ToDictionary(r => r.GetProperty("File").GetString()!);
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
            string copy = CheckHash(Path.Combine(databases, file), printCopy, "Sha256");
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
                    var boxes = view == "CustomerDirectory"
                        ? CompareBoxes(reference, rendered, name, after, Path.Combine(output, name))
                        : null;
                    results.Add(new { name, independentReference, source, copy, nativeHash, candidateHash, measurements, boxes });
                } catch (InvalidDataException ex) {
                    failures++;
                    results.Add(new { name, independentReference, source, copy, nativeHash, candidateHash, difference = ex.Message });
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

    private static OfficeRasterImage Raster(string path, string prefix, int dpi = 144) {
        Run("pdftoppm", "-singlefile", "-png", "-r", dpi.ToString(System.Globalization.CultureInfo.InvariantCulture),
            Path.GetFullPath(path), prefix);
        return OfficeRasterImageDecoder.Decode(File.ReadAllBytes(prefix + ".png"));
    }

    // A missing check mark changes very little ink on a full page. Compare the controls
    // independently, including direct workflow PNGs and the PDF rasters from the same run.
    private static List<object> CompareBoxes(string reference, string rendered, string name, JsonElement entry, string prefix) {
        var images = entry.GetProperty("images").EnumerateArray().ToArray();
        if (images.Length != 3 || images.Any(i => i.GetProperty("page").GetInt32() != 1) ||
            !images.Select(i => i.GetProperty("dpi").GetInt32()).Order().SequenceEqual(new[] { 96, 144, 192 }))
            throw new InvalidDataException($"Expected one CustomerDirectory page at each resolution for {name}.");
        var checks = new List<object>();
        foreach (var image in images) {
            int dpi = image.GetProperty("dpi").GetInt32();
            string png = Path.Combine(rendered, $"png-{dpi}", name + "-page-1.png");
            string pdfRaster = Path.Combine(rendered, $"pdf-checks-{dpi}", name + ".png");
            string pngHash = CheckHash(png, image, "sha256");
            string rasterHash = CheckHash(pdfRaster, image, "pdfRasterSha256");
            string target = Path.GetFullPath(prefix) + $".native-{dpi}";
            var native = Raster(reference, target, dpi);
            double scale = dpi / 72d;
            int Pixel(int points) => (int)Math.Round(points * scale);
            var region = (Pixel(318), Pixel(23), Pixel(336), Pixel(66));
            int tolerance = (int)Math.Floor(scale);
            double nativeArea = MeasureBoxes(native, target, dpi);
            double CompareRaster(string path) {
                var other = OfficeRasterImageDecoder.Decode(File.ReadAllBytes(path));
                double area = MeasureBoxes(other, path, dpi);
                if (Math.Abs(area - nativeArea) > 2)
                    throw new InvalidDataException($"Check mark area differs at {dpi} dpi in {path}.");
                CheckInk(native, other, target, region, tolerance);
                CheckInk(other, native, path, region, tolerance);
                return area;
            }
            double pngArea = CompareRaster(png);
            double pdfArea = CompareRaster(pdfRaster);
            if (Math.Abs(pngArea - pdfArea) > 2)
                throw new InvalidDataException($"Workflow check mark areas differ at {dpi} dpi for {name}.");
            checks.Add(new { dpi, nativeArea, pngArea, pdfArea,
                pngHash, rasterHash, nativeRasterHash = Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(target + ".png"))) });
        }
        return checks;
    }

    private static double MeasureBoxes(OfficeRasterImage page, string path, int dpi) {
        double scale = dpi / 72d;
        // Allow the same half-point A4 tolerance as the PDF check, plus pixel rounding.
        if (Math.Abs(page.Width - 595.4 * scale) > 0.5 * scale + 1 ||
            Math.Abs(page.Height - 842 * scale) > 0.5 * scale + 1)
            throw new InvalidDataException($"Unexpected A4 raster dimensions at {dpi} dpi in {path}.");
        double Ink(int left, int top, int width, int height) {
            double total = 0;
            int right = (int)Math.Round((left + width) * scale);
            int bottom = (int)Math.Round((top + height) * scale);
            for (int y = (int)Math.Round(top * scale); y < bottom; y++)
                for (int x = (int)Math.Round(left * scale); x < right; x++)
                    total += (255 - page.GetPixel(x, y).R) / 255d;
            return total / (scale * scale);
        }
        foreach (int top in new[] { 26, 51 }) {
            if (Ink(320, top + 2, 2, 8) < 1 || Ink(332, top + 2, 2, 8) < 1 ||
                Ink(323, top - 1, 8, 2) < 1 || Ink(323, top + 11, 8, 2) < 1)
                throw new InvalidDataException($"Incomplete check box frame at {top} pt and {dpi} dpi in {path}.");
        }
        double selected = Ink(323, 28, 8, 8);
        if (selected is < 6 or > 26 || Ink(323, 53, 8, 8) > 0.1)
            throw new InvalidDataException($"Expected a checked first box and clear second box at {dpi} dpi in {path}.");
        return selected;
    }

    // Test both directions. Allow one point of raster alignment and antialiasing at edges.
    // Compare chromatic ink separately so a black substitute cannot pass as a logo.
    private static int CheckInk(OfficeRasterImage a, OfficeRasterImage b, string name,
        (int Left, int Top, int Right, int Bottom)? region = null, int tolerance = 2) {
        var bounds = region ?? (0, 0, a.Width, a.Height);
        int count = 0;
        for (int y = bounds.Top; y < bounds.Bottom; y++) {
            for (int x = bounds.Left; x < bounds.Right; x++) {
                var pixel = a.GetPixel(x, y);
                if (Math.Min(pixel.R, Math.Min(pixel.G, pixel.B)) > 160) continue;
                count++;
                if (!Near(x, y, pixel)) throw new InvalidDataException($"Unmatched ink at ({x},{y}) in {name}.");
            }
        }
        if (count == 0) throw new InvalidDataException($"Blank page in {name}.");
        return count;

        bool Near(int x, int y, OfficeColor pixel) {
            for (int j = Math.Max(0, y - tolerance); j <= Math.Min(y + tolerance, b.Height - 1); j++)
                for (int i = Math.Max(0, x - tolerance); i <= Math.Min(x + tolerance, b.Width - 1); i++) {
                    var other = b.GetPixel(i, j);
                    if (Math.Min(other.R, Math.Min(other.G, other.B)) > 220) continue;
                    if (Math.Abs((pixel.R - pixel.G) - (other.R - other.G)) <= 48 &&
                        Math.Abs((pixel.B - pixel.G) - (other.B - other.G)) <= 48) return true;
                }
            return false;
        }
    }
}
