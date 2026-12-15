using OfficeIMO.Word;
using Color = OfficeIMO.OfficeColor;
using OfficeIMO.Drawing;

namespace OfficeIMO.Examples.Utils {
    internal static class AnchoredDiagram {

        internal static void BuildGrid(
            WordDocument document,
            IList<(OfficePresetShapeType type, double wPt, double hPt, Color fill, Color stroke, string label)> shapes,
            int cols = 5,
            double startXpt = 30,
            double startYpt = 80,
            double colStepPt = 110,
            double rowStepPt = 100,
            bool addLabels = true,
            bool addHorizontalConnectors = true,
            bool addVerticalConnectors = true,
            (int fromIndex, int toIndex)? elbowConnector = null,
            string? legend = null
        ) {
            var placed = new List<(double left, double top, double w, double h, string name)>();

            for (int i = 0; i < shapes.Count; i++) {
                int row = i / cols;
                int col = i % cols;
                double left = startXpt + col * colStepPt;
                double top = startYpt + row * rowStepPt;
                var (type, w, h, fill, stroke, label) = shapes[i];

                var p = document.AddParagraph("");
                var shp = p.AddShape(type, OfficeIMO.OfficeLength.Points(w), OfficeIMO.OfficeLength.Points(h), new WordShapeOptions { Left = OfficeIMO.OfficeLength.Points(left), Top = OfficeIMO.OfficeLength.Points(top) });
                shp.FillColor = fill;
                shp.StrokeColor = stroke;
                shp.StrokeWidth = OfficeIMO.OfficeLength.Points(1.5);
                placed.Add((left, top, w, h, string.IsNullOrWhiteSpace(label) ? type.ToString() : label));
            }

            if (addLabels) {
                foreach (var item in placed) {
                    double labelWpt = Math.Max(70, item.w);
                    double labelHpt = 14;
                    double labelLeftPt = item.left + (item.w - labelWpt) / 2.0;
                    double labelTopPt = item.top - (labelHpt + 8);

                    var lp = document.AddParagraph("");
                    var tb = lp.AddTextBox("", new WordTextBoxOptions { Wrapping = WordTextWrapping.InFrontOfText });
                    tb.WrapText = WordTextWrapping.InFrontOfText;
                    tb.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
                    tb.VerticalPositionRelativeFrom = WordVerticalRelativePosition.Page;
                    tb.HorizontalPositionOffset = OfficeLength.Points(labelLeftPt);
                    tb.VerticalPositionOffset = OfficeLength.Points(labelTopPt);
                    tb.Width = OfficeLength.Points(labelWpt);
                    tb.RelativeWidthPercentage = 0;
                    tb.Height = OfficeLength.Points(labelHpt);
                    tb.RelativeHeightPercentage = 0;
                    var para = tb.Paragraphs.Count > 0 ? tb.Paragraphs[0] : document.AddParagraph("");
                    para.Text(item.name)
                        .Alignment(OfficeAlignment.Center);
                }
            }

            if (addHorizontalConnectors) {
                for (int i = 0; i < placed.Count; i++) {
                    int col = i % cols;
                    if (col == cols - 1) continue;
                    var from = placed[i];
                    var to = placed[i + 1];
                    double gapLeft = from.left + from.w;
                    double available = to.left - gapLeft;
                    double arrowH = 12;
                    double arrowW = Math.Max(available - 8, 8);
                    double arrowTop = from.top + (from.h - arrowH) / 2.0;
                    var cp = document.AddParagraph("");
                    var conn = cp.AddShape(OfficePresetShapeType.RightArrow, OfficeIMO.OfficeLength.Points(arrowW), OfficeIMO.OfficeLength.Points(arrowH), new WordShapeOptions { Left = OfficeIMO.OfficeLength.Points(gapLeft + 4), Top = OfficeIMO.OfficeLength.Points(arrowTop) });
                    conn.FillColor = Color.Gray;
                    conn.StrokeColor = Color.DimGray;
                    conn.StrokeWidth = OfficeIMO.OfficeLength.Points(1);
                }
            }

            if (addVerticalConnectors) {
                for (int i = 0; i < placed.Count; i++) {
                    int nextRowIndex = i + cols;
                    if (nextRowIndex >= placed.Count) continue;
                    var from = placed[i];
                    var to = placed[nextRowIndex];
                    double gapTop = from.top + from.h;
                    double available = to.top - gapTop;
                    double arrowW = 12;
                    double arrowH = Math.Max(available - 8, 8);
                    double arrowLeft = from.left + (from.w - arrowW) / 2.0;
                    var vp = document.AddParagraph("");
                    var vconn = vp.AddShape(OfficePresetShapeType.DownArrow, OfficeIMO.OfficeLength.Points(arrowW), OfficeIMO.OfficeLength.Points(arrowH), new WordShapeOptions { Left = OfficeIMO.OfficeLength.Points(arrowLeft), Top = OfficeIMO.OfficeLength.Points(gapTop + 4) });
                    vconn.FillColor = Color.Gray;
                    vconn.StrokeColor = Color.DimGray;
                    vconn.StrokeWidth = OfficeIMO.OfficeLength.Points(1);
                }
            }

            if (legend != null) {
                double legendLeftPt = startXpt;
                double legendTopPt = Math.Max(30, startYpt - 40);
                double legendWpt = 340;
                double legendHpt = 36;
                var lp = document.AddParagraph("");
                var tb = lp.AddTextBox("", new WordTextBoxOptions { Wrapping = WordTextWrapping.InFrontOfText });
                tb.WrapText = WordTextWrapping.InFrontOfText;
                tb.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
                tb.VerticalPositionRelativeFrom = WordVerticalRelativePosition.Page;
                tb.HorizontalPositionOffset = OfficeLength.Points(legendLeftPt);
                tb.VerticalPositionOffset = OfficeLength.Points(legendTopPt);
                tb.Width = OfficeLength.Points(legendWpt);
                tb.RelativeWidthPercentage = 0;
                tb.Height = OfficeLength.Points(legendHpt);
                tb.RelativeHeightPercentage = 0;
                var para = tb.Paragraphs.Count > 0 ? tb.Paragraphs[0] : document.AddParagraph("");
                para.Text(legend)
                    .Alignment(OfficeAlignment.Center);
            }

            if (elbowConnector != null) {
                var (fromIndex, toIndex) = elbowConnector.Value;
                if (fromIndex >= 0 && fromIndex < placed.Count && toIndex >= 0 && toIndex < placed.Count) {
                    var from = placed[fromIndex];
                    var target = placed[toIndex];
                    double elbowX = target.left + target.w / 2.0;
                    double elbowY = from.top + from.h / 2.0;
                    // Horizontal segment to elbowX
                    double hW = Math.Max((elbowX - (from.left + from.w)), 8);
                    double hH = 12;
                    var hp = document.AddParagraph("");
                    var hseg = hp.AddShape(OfficePresetShapeType.RightArrow, OfficeIMO.OfficeLength.Points(hW), OfficeIMO.OfficeLength.Points(hH), new WordShapeOptions { Left = OfficeIMO.OfficeLength.Points(from.left + from.w + 4), Top = OfficeIMO.OfficeLength.Points(elbowY - hH / 2.0) });
                    hseg.FillColor = Color.Gray;
                    hseg.StrokeColor = Color.DimGray;
                    hseg.StrokeWidth = OfficeIMO.OfficeLength.Points(1);
                    // Vertical segment down to target
                    double vH = Math.Max(((target.top + target.h / 2.0) - elbowY), 8);
                    double vW = 12;
                    var vp = document.AddParagraph("");
                    var vseg = vp.AddShape(OfficePresetShapeType.DownArrow, OfficeIMO.OfficeLength.Points(vW), OfficeIMO.OfficeLength.Points(vH), new WordShapeOptions { Left = OfficeIMO.OfficeLength.Points(elbowX - vW / 2.0), Top = OfficeIMO.OfficeLength.Points(elbowY + 2) });
                    vseg.FillColor = Color.Gray;
                    vseg.StrokeColor = Color.DimGray;
                    vseg.StrokeWidth = OfficeIMO.OfficeLength.Points(1);
                }
            }
        }
    }
}
