using System.Globalization;
using System.Security.Cryptography;
using System.Text.Json;
using OfficeIMO.Drawing;

namespace OfficeIMO.Access.Verification {
    // All candidate checks use the same generated reports and native reference
    // geometry. Never take a candidate path from the reference manifest.
    internal abstract class ReportOutputProbe {
        protected readonly string Reference;
        protected readonly Dictionary<string, JsonElement> Reports;
        protected readonly List<object> Pages = new();
        protected int DifferenceCount { get; set; }

        protected ReportOutputProbe(string reference, JsonElement manifest) {
            Reference = reference;
            Reports = manifest.GetProperty("reports").EnumerateArray().ToDictionary(r => r.GetProperty("database").GetString()!);
        }

        internal static void Compare(string format, string reference, string output, string input) {
            if (Directory.Exists(output)) throw new IOException("Use a fresh comparison directory.");
            using var manifest = JsonDocument.Parse(File.ReadAllText(Path.Combine(reference, "reports.json")));
            var root = manifest.RootElement;
            if (root.GetProperty("culture").GetString() != CultureInfo.CurrentCulture.Name)
                throw new InvalidDataException("Run the comparison with the native reference culture.");
            byte[]? font = format == "images" ? File.ReadAllBytes(input) : null;
            if (font == null && Path.TrimEndingDirectorySeparator(Path.GetFullPath(reference))
                .Equals(Path.TrimEndingDirectorySeparator(Path.GetFullPath(input)), StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException("Supply an independent candidate directory.");
            ReportOutputProbe probe = format switch {
                "images" => new ReportImageProbe(reference, root, font, null),
                "pngs" => new ReportImageProbe(reference, root, null, input),
                "html" => new ReportHtmlProbe(reference, root, input),
                _ => throw new ArgumentException("Unknown report comparison format.")
            };
            Directory.CreateDirectory(output);
            ReportReferenceProbe.Create(output, probe);
            if (probe.Reports.Count != 0) throw new InvalidDataException("Unmatched native reports.");
            string layoutWriter = Hash(File.ReadAllBytes(typeof(AccessDocument).Assembly.Location));
            string manifestName = format + (probe.DifferenceCount == 0 ? ".json" : ".differences.json");
            File.WriteAllText(Path.Combine(output, manifestName), JsonSerializer.Serialize(new {
                differences = probe.DifferenceCount,
                referenceWriter = root.GetProperty("writerSha256"),
                layoutWriter,
                writer = font == null ? null : layoutWriter,
                font = font == null ? null : Hash(font),
                dpi = root.TryGetProperty("dpi", out var dpi) ? dpi.GetInt32() : 96, pages = probe.Pages
            }, new JsonSerializerOptions { WriteIndented = true }));
            if (probe.DifferenceCount != 0)
                throw new InvalidDataException($"{probe.DifferenceCount} visual differences across {probe.Pages.Count} pages. See {manifestName}.");
        }

        protected static string Hash(byte[] bytes) => Convert.ToHexString(SHA256.HashData(bytes));

        internal void VerifyLayout(string path) {
            var name = Path.GetFileName(path);
            using var original = JsonDocument.Parse(File.ReadAllText(Path.Combine(Reference, name + ".json")));
            using var current = JsonDocument.Parse(File.ReadAllText(path + ".json"));
            var pages = current.RootElement.GetProperty("pages");
            if (!JsonElement.DeepEquals(original.RootElement.GetProperty("pages"), pages) ||
                pages.GetArrayLength() != Reports[name].GetProperty("pages").GetArrayLength())
                throw new InvalidDataException($"Page content or control geometry changed in {name}.");
            Reports.Remove(name);
        }

        internal abstract void CheckPage(string path, AccessReportPage page, OfficeDrawing drawing);
    }
}
