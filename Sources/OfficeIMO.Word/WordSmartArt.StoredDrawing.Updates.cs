using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public partial class WordSmartArt {
        private const string StoredDrawingNamespace = "http://schemas.microsoft.com/office/drawing/2008/diagram";

        /// <summary>
        /// Writes newer texts to the shapes of a stored drawing, in the formatting of their first paragraph and run. The text
        /// gets smaller until it fits its shape, together with the other texts that had the same size.
        /// </summary>
        private static void WriteTexts(OfficeXmlTree drawing, List<(int Shape, string Text)> changes) {
            var texts = new List<(List<OfficeXmlNode> Runs, int Size, int Fitting)>();
            foreach ((int index, string text) in changes) {
                var shape = new OfficeXmlNode(drawing, index);
                OfficeXmlNode body = shape.Child(StoredDrawingNamespace, "txBody"), first = body.Child(A, "p");
                OfficeXmlNode paragraphStyle = first.Child(A, "pPr"), end = first.Child(A, "endParaRPr");
                OfficeXmlNode runStyle = first.Child(A, "r").Child(A, "rPr") is { Exists: true } style ? style : end;
                int size = runStyle.Int32Attr("sz") ?? 1800;
                var paragraphs = new List<OfficeXmlNode>();
                var runs = new List<OfficeXmlNode>();
                foreach (string line in text.Split('\n')) {
                    OfficeXmlNode paragraph = body.CreateElement(A, "p");
                    if (paragraphStyle.Exists) paragraph.Append(paragraphStyle.Clone());
                    OfficeXmlNode run = paragraph.Append(paragraph.CreateElement(A, "r")), properties = run.Append(run.CreateElement(A, "rPr"));
                    foreach (OfficeXmlAttribute attribute in runStyle.Attributes()) properties.SetAttribute(attribute.LocalName, attribute.Value);
                    foreach (OfficeXmlNode child in runStyle.Elements()) properties.Append(child.Clone());
                    run.Append(run.CreateElement(A, "t")).SetInnerText(line);
                    paragraphs.Add(paragraph);
                    runs.Add(properties);
                }
                foreach (OfficeXmlNode old in body.Elements(A, "p").ToList()) old.Remove();
                foreach (OfficeXmlNode paragraph in paragraphs) body.Append(paragraph);
                texts.Add((runs, size, FittingSize(shape, body.Child(A, "bodyPr"), text, size)));
            }
            foreach (var same in texts.GroupBy(text => text.Size)) {
                int fitting = same.Min(text => text.Fitting);
                foreach (OfficeXmlNode run in same.SelectMany(text => text.Runs)) run.SetInt64Attribute("sz", fitting);
            }
        }

        // The largest size, in hundredths of a point, at which the text is likely to fit, with characters of an average width.
        private static int FittingSize(OfficeXmlNode shape, OfficeXmlNode body, string text, int size) {
            OfficeXmlNode extent = shape.Child(StoredDrawingNamespace, "txXfrm").Child(A, "ext");
            if (extent.IsNone) extent = shape.Child(StoredDrawingNamespace, "spPr").Child(A, "xfrm").Child(A, "ext");
            double width = extent.Int64Attr("cx") ?? 0L, height = extent.Int64Attr("cy") ?? 0L;
            double across = (body.Int32Attr("lIns") ?? 91440) + (body.Int32Attr("rIns") ?? 91440), down = (body.Int32Attr("tIns") ?? 45720) + (body.Int32Attr("bIns") ?? 45720);
            if (body.Attr("vert") is { } vertical && vertical != "horz") (width, height, across, down) = (height, width, down, across);
            (width, height) = ((width - across) / 12700D, (height - down) / 12700D);
            int[][] lines = text.Split('\n').Select(line => line.Split(' ').Select(word => word.Sum(character => character >= '\u1100' ? 2 : 1)).ToArray()).ToArray();
            for (; size > 500; size -= 100) {
                double perLine = width / (0.56D * size / 100D);
                int count = 0;
                foreach (int[] words in lines) {
                    count++;
                    double used = 0D;
                    foreach (int word in words) {
                        if (used > 0D && used + 1D + word > perLine) (count, used) = (count + 1, 0D);
                        used += used > 0D ? word + 1D : word;
                    }
                }
                if (lines.All(words => words.All(word => word <= perLine)) && count * 1.15D * size / 100D <= height) break;
            }
            return size;
        }

        /// <summary>Makes a drawing of a larger frame smaller, its text included, puts it in the middle and says whether it did.</summary>
        private static bool FitFrame(OfficeXmlNode group, double width, double height) {
            double left = 0D, top = 0D, right = 0D, bottom = 0D;
            foreach (OfficeXmlNode transform in group.Elements().Select(child => child.Child(WordXml.Wps, "spPr").Child(A, "xfrm")).Where(transform => transform.Exists)) {
                double x = (transform.Child(A, "off").Int64Attr("x") ?? 0L) / 12700D, y = (transform.Child(A, "off").Int64Attr("y") ?? 0L) / 12700D;
                double w = (transform.Child(A, "ext").Int64Attr("cx") ?? 0L) / 12700D, h = (transform.Child(A, "ext").Int64Attr("cy") ?? 0L) / 12700D;
                // A shape on its side takes its height across.
                if (Math.Abs(Math.Sin((transform.Int32Attr("rot") ?? 0) / 60000D * Math.PI / 180D)) > Math.Sqrt(0.5D)) (x, y, w, h) = (x + (w - h) / 2D, y + (h - w) / 2D, h, w);
                (left, top, right, bottom) = (Math.Min(left, x), Math.Min(top, y), Math.Max(right, x + w), Math.Max(bottom, y + h));
            }
            // Shapes may reach a little past the frame they were drawn for.
            if (right - left <= width * 1.1D + 1D && bottom - top <= height * 1.1D + 1D) return false;
            double scale = Math.Min(width / (right - left), height / (bottom - top));
            // What is left of the frame is on both sides, as in the layouts of Office.
            double shiftX = ((width - (right - left) * scale) / 2D - left * scale) * 12700D, shiftY = ((height - (bottom - top) * scale) / 2D - top * scale) * 12700D;
            foreach (OfficeXmlNode shape in group.Elements().Where(child => child.Is(WordXml.Wps, "wsp"))) {
                OfficeXmlNode text = shape.Child(WordXml.Wps, "txBody"), body = text.Child(A, "bodyPr");
                if (text.Exists) {
                    // Insets that are not given have a size too.
                    foreach ((string name, int inset) in new[] { ("lIns", 91440), ("tIns", 45720), ("rIns", 91440), ("bIns", 45720) })
                        if (body.Exists && body.Attr(name) == null) body.SetInt64Attribute(name, inset);
                }
                foreach (OfficeXmlNode node in shape.DescendantElements().ToList()) {
                    // The points of a freeform are in the coordinates of its path.
                    string[] lengths = node.LocalName switch {
                        "off" => new[] { "x", "y" },
                        "ext" => new[] { "cx", "cy" },
                        "bodyPr" => new[] { "lIns", "tIns", "rIns", "bIns" },
                        "pPr" => new[] { "marL", "marR", "indent" },
                        _ => Array.Empty<string>()
                    };
                    foreach (string name in lengths)
                        if (node.Int64Attr(name) is { } length) node.SetInt64Attribute(name, (long)Math.Round(length * scale + (name == "x" ? shiftX : name == "y" ? shiftY : 0D)));
                    if (node.Int64Attr("sz") is { } size) node.SetInt64Attribute("sz", Math.Max(100L, (long)(size * scale / 100D) * 100L));
                    if (node.Is(A, "spcPts") && node.Int64Attr("val") is { } space) node.SetInt64Attribute("val", (long)Math.Round(space * scale));
                }
            }
            return true;
        }
    }
}
