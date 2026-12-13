using System.Text.Json;
using OfficeIMO.Drawing;

namespace OfficeIMO.Access.Verification {
    internal sealed class ReportImageProbe : ReportOutputProbe {
        private readonly int _dpi;
        private readonly string? _candidate;
        private readonly OfficeImageExportOptions _options = new() { LossPolicy = OfficeLossPolicy.Fail };

        internal ReportImageProbe(string reference, JsonElement manifest, byte[]? font, string? candidate)
            : base(reference, manifest) {
            _candidate = candidate;
            _dpi = manifest.TryGetProperty("dpi", out var dpi) ? dpi.GetInt32() : 96;
            if (_dpi is not (96 or 144 or 192)) throw new InvalidDataException("Unsupported report resolution.");
            _options.Scale = _dpi / 72d;
            if (font != null) _options.Fonts.Add("Arial", font);
        }

        internal override void CheckPage(string path, AccessReportPage page, OfficeDrawing drawing) {
            var name = Path.GetFileName(path);
            string file = $"{name}-page-{page.Number}.png";
            var record = Reports[name].GetProperty("pages")[page.Number - 1];
            byte[] original = File.ReadAllBytes(Path.Combine(Reference, file));
            if (record.GetProperty("page").GetInt32() != page.Number || record.GetProperty("rasterSha256").GetString() != Hash(original))
                throw new InvalidDataException($"Native raster mismatch for {file}.");
            byte[] candidate;
            if (_candidate == null) {
                var image = drawing.ToImage(_options);
                if (image.Diagnostics.Count != 0) throw new InvalidDataException($"Image export diagnostics for {file}.");
                candidate = image.Bytes;
                File.WriteAllBytes(Path.Combine(Path.GetDirectoryName(path)!, file), candidate);
            } else {
                if (page.Number == 1 && Directory.EnumerateFiles(_candidate, name + "-page-*.png").Count() !=
                    Reports[name].GetProperty("pages").GetArrayLength())
                    throw new InvalidDataException($"Unexpected candidate page count for {name}.");
                candidate = File.ReadAllBytes(Path.Combine(_candidate, file));
                if (!candidate.AsSpan().StartsWith(new byte[] { 137, 80, 78, 71, 13, 10, 26, 10 }))
                    throw new InvalidDataException($"Expected PNG data for {file}.");
            }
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
            var differences = new List<object>();
            foreach (var placement in page.Sections) {
                foreach (var control in placement.Content.Layout.Children) {
                    int x = Pixel(placement.Left + control.Left!.Value);
                    int y = Pixel(placement.Top + control.Top!.Value);
                    int right = Pixel(placement.Left + control.Left.Value + control.Width!.Value);
                    int bottom = Pixel(placement.Top + control.Top.Value + control.Height!.Value);
                    for (int line = y - 1; line <= bottom + 1; line++)
                        Array.Fill(occupied, true, line * after.Width + x - 1, right - x + 3);
                    var a = TextBounds(before, x, y, right, bottom)
                        ?? throw new InvalidDataException($"Missing reference text at {file} ({x},{y}).");
                    var measured = TextBounds(after, x, y, right, bottom);
                    controls++;
                    if (measured is { } b) {
                        int delta = Math.Max(Math.Max(Math.Abs(a.Left - b.Left), Math.Abs(a.Right - b.Right)),
                            Math.Max(Math.Abs(a.Top - b.Top), Math.Abs(a.Bottom - b.Bottom)));
                        double change = (double)b.Ink / a.Ink - 1;
                        if (delta / _options.Scale > 1.5 || Math.Abs(change) > 0.10)
                            differences.Add(new { kind = "text", control.Name, x, y, offsetPixels = delta,
                                inkChange = change, referenceInk = a.Ink, candidateInk = b.Ink });
                        maxOffset = Math.Max(maxOffset, delta);
                        maxInkChange = Math.Max(maxInkChange, Math.Abs(change));
                    } else {
                        differences.Add(new { kind = "missingText", control.Name, x, y });
                    }
                    if (control.NativeKind != 109) continue;
                    frames++;
                    CheckEdge(x, y, right, true);
                    CheckEdge(x, bottom, right, true);
                    CheckEdge(y, x, bottom, false);
                    CheckEdge(y, right, bottom, false);
                }
            }
            var pixels = after.GetPixels();
            int transparent = 0, colored = 0, outside = 0;
            for (int i = 0; i < occupied.Length; i++) {
                int offset = i * 4;
                if (pixels[offset + 3] != 255) transparent++;
                if (pixels[offset] != pixels[offset + 1] || pixels[offset] != pixels[offset + 2]) colored++;
                if (!occupied[i] && pixels[offset] != 255) outside++;
            }
            if (transparent + colored + outside != 0)
                differences.Add(new { kind = "unexpectedPixels", transparent, colored, outside });
            DifferenceCount += differences.Count;
            Pages.Add(new { file, reference = Hash(original), candidate = Hash(candidate), controls, frames, maxOffset, maxInkChange, differences });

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
                if (native < 0.9 || native > 1.1)
                    throw new InvalidDataException($"Invalid reference frame at {file} ({start},{axis}), coverage {native}.");
                if (actual < 0.9 || actual > 1.6)
                    differences.Add(new { kind = "frame", horizontal, start, axis, end, referenceCoverage = native, candidateCoverage = actual });
            }
        }

        private int Pixel(OfficeLength length) => (int)Math.Round(length.ToPoints() * _dpi / 72);

        private static (int Left, int Top, int Right, int Bottom, long Ink)? TextBounds(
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
            if (l > r) return null;
            return (l, t, r, b, ink);
        }
    }
}
