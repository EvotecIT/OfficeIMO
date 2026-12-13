using System.Globalization;
using System.Text.Json;
using System.Xml.Linq;
using OfficeIMO.Drawing;

namespace OfficeIMO.Access.Verification {
    // Checks the fixed-page XHTML exported by Reporting for the inventory corpus.
    // These are markup measurements. A browser can still substitute a different font.
    internal sealed class ReportHtmlProbe(string reference, JsonElement manifest, string candidate)
        : ReportOutputProbe(reference, manifest) {
        private XElement[] _sections = [];
        private string _hash = "";
        private bool _blackTextDefault;

        internal override void CheckPage(string path, AccessReportPage page, OfficeDrawing drawing) {
            var name = Path.GetFileName(path);
            if (page.Number == 1) {
                var bytes = File.ReadAllBytes(Path.Combine(candidate, name + ".html"));
                _hash = Hash(bytes);
                using var stream = new MemoryStream(bytes);
                var document = XDocument.Load(stream);
                _sections = document.Descendants("section").ToArray();
                var css = document.Descendants("style").Single().Value;
                // Reporting emits either the shared text rule or an inline RGB override.
                _blackTextDefault = css.Contains(".report-text{white-space:pre-wrap;color:#000;", StringComparison.Ordinal);
                string sheet = FormattableString.Invariant($"width:{drawing.Width:R}pt;height:{drawing.Height:R}pt");
                if (_sections.Length != Reports[name].GetProperty("pages").GetArrayLength() ||
                    !css.Contains(".report-size-1{page:report-1;" + sheet + "}", StringComparison.Ordinal) ||
                    !css.Contains(".report-clip{overflow:hidden}", StringComparison.Ordinal))
                    throw new InvalidDataException($"Unexpected fixed HTML page count or paper size for {name}.");
            }

            var section = _sections[page.Number - 1];
            if ((string?)section.Attribute("class") != "report-page report-size-1")
                throw new InvalidDataException($"Unexpected page size class in {name} page {page.Number}.");
            var items = section.Elements().ToArray();
            XNamespace svg = "http://www.w3.org/2000/svg";
            if (items.Length == 1 && items[0].Name == svg + "svg") {
                // Compare the entire page with the direct Access drawing, including
                // the paper, each clipped group and page-specific clip references.
                string prefix = "sheet" + (page.Number - 1).ToString(CultureInfo.InvariantCulture) + "-";
                var expected = XElement.Parse(OfficeDrawingSvgExporter.ToSvg(drawing, 1, OfficeSvgSizeUnit.Point, null, prefix));
                if (!XNode.DeepEquals(items[0], expected) || section.Nodes().Count() != 1)
                    throw new InvalidDataException($"Fixed SVG differs in {name} page {page.Number}.");
                Pages.Add(new { file = name + ".html", candidate = _hash, page.Number,
                    texts = items[0].Descendants(svg + "text").Count(),
                    frames = items[0].Elements(svg + "rect").Skip(1).Count() });
                return;
            }
            int index = 0, frames = 0, texts = 0;
            foreach (var element in drawing.Elements.Skip(1)) {
                InvalidDataException Mismatch() => new($"HTML item {index} differs in {name} page {page.Number}.");
                if (index >= items.Length) throw Mismatch();
                var item = items[index++];
                if (element is OfficeDrawingShape shape && shape.Shape.Kind == OfficeShapeKind.Rectangle) {
                    string viewBox = FormattableString.Invariant($"0 0 {drawing.Width:R} {drawing.Height:R}");
                    var rect = item.Element("rect");
                    if (item.Name != "svg" || item.Elements().Count() != 1 || rect == null ||
                        (string?)item.Attribute("viewBox") != viewBox || (string?)item.Attribute("class") != "report-drawing" ||
                        (string?)rect.Attribute("fill") != "none" ||
                        (double?)rect.Attribute("x") != shape.X || (double?)rect.Attribute("y") != shape.Y ||
                        (double?)rect.Attribute("width") != shape.Shape.Width || (double?)rect.Attribute("height") != shape.Shape.Height ||
                        (double?)rect.Attribute("stroke-width") != .25 || (string?)rect.Attribute("stroke") != "#000000")
                        throw Mismatch();
                    frames++;
                } else if (element is OfficeDrawingGroup group && group.Drawing.Elements.Single() is OfficeDrawingText text) {
                    if (item.Name != "div" || item.Value != text.Text || item.HasElements ||
                        (string?)item.Attribute("class") != "report-text report-line report-clip") throw Mismatch();
                    var style = ((string?)item.Attribute("style") ?? "").Split(';', StringSplitOptions.RemoveEmptyEntries)
                        .Select(s => s.Split(':', 2)).ToDictionary(pair => pair[0].Trim(), pair => pair[1].Trim());
                    bool Matches(string property, double value) => style.TryGetValue(property, out var raw) &&
                        raw.EndsWith("pt", StringComparison.Ordinal) &&
                        double.TryParse(raw[..^2], NumberStyles.Float, CultureInfo.InvariantCulture, out var points) &&
                        Math.Abs(points - value) < .001;
                    var pad = text.Padding;
                    if (style.TryGetValue("color", out var color) ? color is not ("#000" or "#000000") : !_blackTextDefault)
                        throw new InvalidDataException($"Expected black text at HTML item {index} in {name} page {page.Number}.");
                    // An explicit OpenType setting takes precedence over font-kerning.
                    // Accept the two forms used for nominal advances on this fixed layout.
                    bool nominal = style.TryGetValue("font-feature-settings", out var features)
                        ? features is "\"kern\" 0" or "'kern' 0" or "\"kern\" off" or "'kern' off"
                        : style.GetValueOrDefault("font-kerning") == "none";
                    if (!nominal)
                        throw new InvalidDataException($"Expected disabled kerning at HTML item {index} in {name} page {page.Number}.");
                    if (!style.TryGetValue("font-family", out var family) || !family.StartsWith("\"Arial\",", StringComparison.Ordinal) ||
                        !Matches("line-height", text.Font.Size * 1.2) || !Matches("left", group.X + pad.Left) || !Matches("top", group.Y + pad.Top) ||
                        !Matches("width", group.ClipPath.Width - pad.Horizontal) ||
                        !Matches("height", group.ClipPath.Height - pad.Vertical) || !Matches("font-size", text.Font.Size) ||
                        style.GetValueOrDefault("text-align", "left") != (text.Alignment == OfficeTextAlignment.Right ? "right" : "left"))
                        throw Mismatch();
                    texts++;
                } else throw Mismatch();
            }
            if (index != items.Length) throw new InvalidDataException($"Unexpected extra items in {name} page {page.Number}.");
            Pages.Add(new { file = name + ".html", candidate = _hash, page.Number, texts, frames });
        }
    }
}
