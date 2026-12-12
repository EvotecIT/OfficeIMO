using System.Globalization;
using System.Security.Cryptography;
using System.Text.Json;
using OfficeIMO.Drawing;

namespace OfficeIMO.Access.Verification {
    // Compares the fixed Inventory corpus with the Access PDF rasters. Reference
    // file names come from the probe, never from paths supplied by the manifest.
    internal sealed class ReportImageProbe {
        private readonly string _reference;
        private readonly Dictionary<string, JsonElement> _reports;
        private readonly int _dpi;
        private readonly OfficeImageExportOptions _options = new() { LossPolicy = OfficeLossPolicy.Fail };
        private readonly List<object> _pages = new();

        private ReportImageProbe(string reference, JsonElement manifest, byte[] font) {
            _reference = reference;
            _dpi = manifest.TryGetProperty("dpi", out var dpi) ? dpi.GetInt32() : 96;
            if (_dpi is not (96 or 144 or 192)) throw new InvalidDataException("Unsupported report resolution.");
            _options.Scale = _dpi / 72d;
            _reports = manifest.GetProperty("reports").EnumerateArray().ToDictionary(r => r.GetProperty("database").GetString()!);
            _options.Fonts.Add("Arial", font);
        }

        internal static void Compare(string reference, string output, string fontPath) {
            if (Directory.Exists(output)) throw new IOException("Use a fresh image comparison directory.");
            using var manifest = JsonDocument.Parse(File.ReadAllText(Path.Combine(reference, "reports.json")));
            var root = manifest.RootElement;
            if (root.GetProperty("culture").GetString() != CultureInfo.CurrentCulture.Name)
                throw new InvalidDataException("Run the image comparison with the native reference culture.");
            byte[] font = File.ReadAllBytes(fontPath);
            var probe = new ReportImageProbe(reference, root, font);
            Directory.CreateDirectory(output);
            ReportReferenceProbe.Create(output, probe);
            if (probe._reports.Count != 0) throw new InvalidDataException("Unmatched native reports.");
            File.WriteAllText(Path.Combine(output, "images.json"), JsonSerializer.Serialize(new {
                referenceWriter = root.GetProperty("writerSha256"),
                writer = Hash(File.ReadAllBytes(typeof(AccessDocument).Assembly.Location)),
                font = Hash(font), dpi = probe._dpi, pages = probe._pages
            }, new JsonSerializerOptions { WriteIndented = true }));
        }

        private static string Hash(byte[] bytes) => Convert.ToHexString(SHA256.HashData(bytes));

        internal void VerifyLayout(string path) {
            var name = Path.GetFileName(path);
            using var original = JsonDocument.Parse(File.ReadAllText(Path.Combine(_reference, name + ".json")));
            using var current = JsonDocument.Parse(File.ReadAllText(path + ".json"));
            var pages = current.RootElement.GetProperty("pages");
            if (!JsonElement.DeepEquals(original.RootElement.GetProperty("pages"), pages) ||
                pages.GetArrayLength() != _reports[name].GetProperty("pages").GetArrayLength())
                throw new InvalidDataException($"Page content or control geometry changed in {name}.");
            _reports.Remove(name);
        }

        internal void Render(string path, AccessReportPage page, OfficeDrawing drawing) {
            var name = Path.GetFileName(path);
            string file = $"{name}-page-{page.Number}.png";
            var record = _reports[name].GetProperty("pages")[page.Number - 1];
            byte[] original = File.ReadAllBytes(Path.Combine(_reference, file));
            if (record.GetProperty("page").GetInt32() != page.Number || record.GetProperty("rasterSha256").GetString() != Hash(original))
                throw new InvalidDataException($"Native raster mismatch for {file}.");
            var image = drawing.ToImage(_options);
            if (image.Diagnostics.Count != 0) throw new InvalidDataException($"Image export diagnostics for {file}.");
            byte[] candidate = image.Bytes;
            File.WriteAllBytes(Path.Combine(Path.GetDirectoryName(path)!, file), candidate);
            var before = OfficeRasterImageDecoder.Decode(original);
            var after = OfficeRasterImageDecoder.Decode(candidate);
            // Access exports a height of 842.01 points for the 842-point A4 sheet.
            // Poppler rounds this up to one additional blank row at 144 dpi.
            double height = record.GetProperty("heightPoints").GetDouble();
            if (before.Width != after.Width || before.Height != Math.Ceiling(height * _options.Scale) ||
                Math.Abs(height - drawing.Height) >= 0.05 || after.Height != Math.Ceiling(drawing.Height * _options.Scale) ||
                (before.Height != after.Height && !(_dpi == 144 && before.Height == after.Height + 1 &&
                    Enumerable.Range(0, before.Width).All(x => before.GetPixel(x, after.Height).Equals(OfficeColor.White)))))
                throw new InvalidDataException($"Page dimensions differ for {file}.");

            var occupied = new bool[checked(after.Width * after.Height)];
            int controls = 0, frames = 0, maxOffset = 0;
            double maxInkChange = 0;
            foreach (var placement in page.Sections) {
                foreach (var control in placement.Content.Layout.Children) {
                    int x = Pixel(page.Settings.LeftMargin + control.Left!.Value);
                    int y = Pixel(placement.Top + control.Top!.Value);
                    int right = Pixel(page.Settings.LeftMargin + control.Left.Value + control.Width!.Value);
                    int bottom = Pixel(placement.Top + control.Top.Value + control.Height!.Value);
                    for (int line = y - 1; line <= bottom + 1; line++)
                        Array.Fill(occupied, true, line * after.Width + x - 1, right - x + 3);
                    var a = TextBounds(before, x, y, right, bottom);
                    var b = TextBounds(after, x, y, right, bottom);
                    int delta = Math.Max(Math.Max(Math.Abs(a.Left - b.Left), Math.Abs(a.Right - b.Right)),
                        Math.Max(Math.Abs(a.Top - b.Top), Math.Abs(a.Bottom - b.Bottom)));
                    double change = Math.Abs(1 - (double)b.Ink / a.Ink);
                    if (delta / _options.Scale > 1.5 || change > 0.10)
                        throw new InvalidDataException($"Text differs at {file} {control.Name} ({x},{y}), {delta}px and {change:P2} ink.");
                    controls++;
                    maxOffset = Math.Max(maxOffset, delta);
                    maxInkChange = Math.Max(maxInkChange, change);
                    if (control.NativeKind != 109) continue;
                    frames++;
                    CheckEdge(x, y, right, true);
                    CheckEdge(x, bottom, right, true);
                    CheckEdge(y, x, bottom, false);
                    CheckEdge(y, right, bottom, false);
                }
            }
            var pixels = after.GetPixels();
            for (int i = 0; i < occupied.Length; i++) {
                int offset = i * 4;
                if (pixels[offset + 3] != 255 || pixels[offset] != pixels[offset + 1] || pixels[offset] != pixels[offset + 2] ||
                    (!occupied[i] && pixels[offset] != 255))
                    throw new InvalidDataException($"Unexpected color, transparency or marks outside the controls in {file}.");
            }
            _pages.Add(new { file, reference = Hash(original), candidate = Hash(candidate), controls, frames, maxOffset, maxInkChange });

            void CheckEdge(int start, int axis, int end, bool horizontal) {
                // A black hairline can straddle two pixels. Inspect the median
                // coverage along each side, excluding corners and nearby glyphs.
                double Coverage(OfficeRasterImage raster) {
                    var weights = new int[end - start - 8];
                    for (int i = 0; i < weights.Length; i++) {
                        int along = start + i + 4;
                        for (int pos = axis - 1; pos <= axis + 1; pos++)
                            weights[i] += 255 - (horizontal ? raster.GetPixel(along, pos) : raster.GetPixel(pos, along)).R;
                    }
                    Array.Sort(weights);
                    return weights[weights.Length / 2] / 255d;
                }
                double native = Coverage(before), actual = Coverage(after);
                if (native < 0.9 || native > 1.1 || actual < 0.9 || actual > 1.6)
                    throw new InvalidDataException($"Frame differs at {file} ({start},{axis}), coverage {native} vs {actual}.");
            }
        }

        private int Pixel(int twips) => (int)Math.Round(twips * (double)_dpi / 1440);

        private static (int Left, int Top, int Right, int Bottom, long Ink) TextBounds(
            OfficeRasterImage raster, int x, int y, int right, int bottom) {
            int l = right, r = x, t = bottom, b = y;
            long ink = 0;
            // Keep the 2px border zone out of the text comparison.
            for (int row = y + 2; row < bottom - 2; row++) {
                for (int column = x + 2; column < right - 2; column++) {
                    int darkness = 255 - raster.GetPixel(column, row).R;
                    ink += darkness;
                    if (darkness <= 40) continue;
                    l = Math.Min(l, column);
                    r = Math.Max(r, column);
                    t = Math.Min(t, row);
                    b = Math.Max(b, row);
                }
            }
            if (l > r) throw new InvalidDataException($"Missing text at ({x},{y}).");
            return (l, t, r, b, ink);
        }
    }
}
