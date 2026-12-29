using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Excel.LegacyXls;
using System.IO.Compression;
using System.Xml.Linq;
using Xunit;

namespace OfficeIMO.Tests {
    /// <summary>Saves text boxes, shapes, connectors, groups and SmartArt as .xls and reads them back.</summary>
    public class ExcelLegacyXlsShapes {
        private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
        private static readonly XNamespace Xdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
        private static readonly OfficeColor Red = OfficeColor.FromRgb(200, 30, 30), Yellow = OfficeColor.FromRgb(250, 230, 60);

        [Fact]
        public void ShapesKeepTheirTextLookAndPlace() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.AddShape("B2:D6", new ExcelShapeOptions {
                TextBox = true, Name = "Note", AltText = "Zażółć", Fill = OfficeShapeFill.Solid(Yellow), StrokeColor = Red, StrokeWidth = OfficeLength.Points(2.25),
                StrokeDashStyle = OfficeStrokeDashStyle.Dash, TextAlignment = OfficeAlignment.Center, TextVerticalAlignment = OfficeTextVerticalAlignment.Bottom,
                TextRuns = new[] {
                    new ExcelRichTextRun("Big ") { FontFamily = "Arial", FontSize = OfficeLength.Points(18), Bold = true, Color = Red },
                    new ExcelRichTextRun("żółty\nline") { FontFamily = "Arial", FontSize = OfficeLength.Points(9), Italic = true, Color = OfficeColor.Black }
                }
            });
            sheet.AddShape("F2:H6", new ExcelShapeOptions {
                Name = "Arrow", ShapeType = OfficePresetShapeType.RightArrow, Rotation = 90, HorizontalFlip = true, Placement = ExcelDrawingPlacement.FreeFloating,
                Fill = OfficeShapeFill.LinearGradient(45, new[] { new OfficeGradientStop(0, Red), new OfficeGradientStop(0.25, OfficeColor.White), new OfficeGradientStop(1, Yellow) })
            });
            sheet.AddShape("B10:D14", new ExcelShapeOptions { Name = "Hatched", Fill = OfficeShapeFill.Patterned(OfficePresetPatternType.Trellis, Red, Yellow), Text = "Down", TextDirection = OfficeDrawingTextDirection.Vertical270 });
            sheet.AddShape("F10:H14", new ExcelShapeOptions { Name = "Clear", ShapeType = OfficePresetShapeType.Ellipse, Fill = OfficeShapeFill.Solid(OfficeColor.FromRgba(200, 30, 30, 102)) });

            ExcelSheet saved = SaveAsXls(document).Sheets[0];
            Assert.Equal(new[] { "Note", "Arrow", "Hatched", "Clear" }, saved.Shapes.Select(shape => shape.Name));
            ExcelShape note = saved.Shapes[0];
            Assert.True(note.IsTextBox);
            Assert.Equal(("Zażółć", "Big żółty\nline"), (note.AltText, note.Text));
            Assert.Equal((2, 2, 7, 5), (note.RowIndex, note.ColumnIndex, note.ToRowIndex!.Value, note.ToColumnIndex!.Value));
            Assert.Equal((Yellow, Red, 2.25, OfficeStrokeDashStyle.Dash), (note.Fill!.Color, note.StrokeColor!.Value, note.StrokeWidth.ToPoints(), note.StrokeDashStyle));
            Assert.Equal((OfficeAlignment.Center, OfficeTextVerticalAlignment.Bottom), (note.TextAlignment, note.TextVerticalAlignment));
            Assert.Equal(new (string, string?, double, bool, bool, OfficeColor?)[] { ("Big ", "Arial", 18, true, false, Red), ("żółty\n", "Arial", 9, false, true, OfficeColor.Black), ("line", "Arial", 9, false, true, OfficeColor.Black) },
                note.TextRuns.Select(run => (run.Text, run.FontFamily, run.FontSize!.Value.ToPoints(), run.Bold, run.Italic, run.Color)));

            ExcelShape arrow = saved.Shapes[1];
            Assert.Equal((OfficePresetShapeType.RightArrow, 90D, true, false, ExcelDrawingPlacement.FreeFloating),
                (arrow.ShapeType!.Value, arrow.Rotation, arrow.HorizontalFlip, arrow.VerticalFlip, arrow.Placement));
            Assert.Equal((OfficeShapeFillKind.LinearGradient, 45D), (arrow.Fill!.Kind, arrow.Fill.GradientAngleDegrees));
            Assert.Equal(new[] { (0D, Red), (0.25, OfficeColor.White), (1D, Yellow) }, arrow.Fill.GradientStops.Select(stop => (stop.Offset, stop.Color)));
            Assert.False(arrow.HasStroke);
            Assert.Equal(sheet.Shapes[1].Width.ToPoints(), arrow.Width.ToPoints(), 0);
            Assert.Equal(sheet.Shapes[1].Height.ToPoints(), arrow.Height.ToPoints(), 0);

            Assert.Equal((OfficePresetPatternType.Trellis, Red, Yellow, OfficeDrawingTextDirection.Vertical270),
                (saved.Shapes[2].Fill!.Pattern, saved.Shapes[2].Fill!.Color, saved.Shapes[2].Fill!.BackgroundColor, saved.Shapes[2].TextDirection!.Value));
            Assert.Equal(102, saved.Shapes[3].Fill!.Color.A);
        }

        [Fact]
        public void GroupsConnectorsChartsAndCommentsKeepTheirOrder() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.CellValue(1, 2, "Series");
            for (int row = 2; row <= 4; row++) {
                sheet.CellValue(row, 1, "Item " + row);
                sheet.CellValue(row, 2, row);
            }
            var small = new ExcelShapeOptions { Width = OfficeLength.Points(40), Height = OfficeLength.Points(20), Fill = OfficeShapeFill.Solid(Red) };
            ExcelShape Add(string name, double x, double y) {
                small.Name = name;
                return sheet.AddShape(OfficeLength.Points(x), OfficeLength.Points(y), small);
            }
            Add("Back", 200, 10);
            ExcelGroupShape inner = sheet.GroupShapes(new ExcelDrawingObject[] { Add("One", 100, 200), Add("Two", 160, 230) }, "Inner");
            ExcelImage picture = sheet.AddImage(20, 6, OfficePngWriter.Encode(new OfficeRasterImage(20, 10)), new ExcelImageOptions { Name = "Picture", Rotation = 30 });
            sheet.GroupShapes(new ExcelDrawingObject[] { inner, picture }, "Outer");
            sheet.AddChart(OfficeChartType.ColumnClustered, new ExcelChartDataRange("Data", 1, 1, 3, 1), new ExcelChartOptions { Title = "Chart", Row = 3, Column = 8 });
            sheet.AddConnector(OfficeLength.Points(20), OfficeLength.Points(150), OfficeLength.Points(200), OfficeLength.Points(120), new ExcelConnectorOptions {
                Name = "Link", Kind = OfficeConnectorKind.Elbow, StrokeColor = Red, StrokeWidth = OfficeLength.Points(1.5), EndArrow = OfficeLineMarkerKind.Triangle
            });
            sheet.AddComment(6, 1, "Beside the shapes");
            string[] order = AnchoredNames(document);
            (double X, double Y, double Width, double Height)[] frames = GroupFrames(document);

            using ExcelDocument reopened = SaveAsXls(document);
            ExcelSheet saved = reopened.Sheets[0];
            Assert.Equal(order, AnchoredNames(reopened));
            ExcelGroupShape outer = Assert.Single(saved.Groups);
            Assert.Equal(new[] { "Inner", "Picture" }, outer.Children.Select(child => child.Name));
            Assert.Equal(new[] { "One", "Two" }, Assert.IsType<ExcelGroupShape>(outer.Children[0]).Children.Select(child => child.Name));
            Assert.Equal(30, Assert.IsType<ExcelImage>(outer.Children[1]).Rotation, 3);
            Assert.All(frames.Zip(GroupFrames(reopened), (before, after) => (before, after)), pair => {
                Assert.Equal(pair.before.X, pair.after.X, 2);
                Assert.Equal(pair.before.Y, pair.after.Y, 2);
                Assert.Equal(pair.before.Width, pair.after.Width, 2);
                Assert.Equal(pair.before.Height, pair.after.Height, 2);
            });

            ExcelConnector link = saved.GetConnector("Link")!;
            Assert.Equal((OfficeConnectorKind.Elbow, Red, 1.5, OfficeLineMarkerKind.None, OfficeLineMarkerKind.Triangle),
                (link.Kind, link.StrokeColor!.Value, link.StrokeWidth.ToPoints(), link.StartArrow, link.EndArrow));
            Assert.Single(saved.Charts);
            Assert.Contains("Beside the shapes", Assert.Single(saved.GetComments()).Text);
        }

        [Fact]
        public void ShapesTheFormatCannotHoldKeepTheirOutlineAndAreReported() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.AddShape("B2:D6", new ExcelShapeOptions { Name = "Seven", ShapeType = OfficePresetShapeType.Heptagon, Fill = OfficeShapeFill.Solid(Red) });
            sheet.AddShape("F2:H6", new ExcelShapeOptions {
                Name = "Round", Fill = OfficeShapeFill.PathGradient(OfficeGradientPathShape.Circle, new[] { new OfficeGradientStop(0, Red), new OfficeGradientStop(1, Yellow) })
            });

            Assert.Throws<OfficeConversionException>(() => document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls }));
            var messages = new List<string>();
            using ExcelDocument saved = SaveAsXls(document, messages);
            Assert.Contains(messages, message => message.Contains("freeform", StringComparison.Ordinal) && message.Contains("gradients", StringComparison.Ordinal));
            XElement[] shapes = Drawing(saved).Descendants(Xdr + "sp").ToArray();
            Assert.Equal(7, shapes[0].Descendants(A + "path").Single().Descendants(A + "pt").Select(point => point.ToString()).Distinct().Count());
            Assert.Equal(OfficeShapeFillKind.Picture, saved.Sheets[0].GetShape("Round")!.Fill!.Kind);
            // The page shows the freeform as it showed the preset shape: painted in the middle of its frame and empty in the corner.
            OfficeRasterImage Page(ExcelDocument workbook) {
                Assert.True(OfficeRasterImageDecoder.TryDecode(workbook.Sheets[0].Range("B2:D6").ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Png, Gridlines = null }).Bytes, out OfficeRasterImage? page));
                return page!;
            }
            OfficeRasterImage before = Page(document), after = Page(saved);
            Assert.Equal((Red, true), (after.GetPixel(after.Width / 2, after.Height / 2), after.GetPixel(2, 2) != Red));
            Assert.Equal((Red, true), (before.GetPixel(before.Width / 2, before.Height / 2), before.GetPixel(2, 2) != Red));
        }

        [Fact]
        public void SmartArtBecomesAGroupOfItsShapes() {
            using ExcelDocument document = ExcelDocument.Load(new MemoryStream(ExcelSmartArtDrawingTests.CreateWorkbook()));
            using ExcelDocument saved = SaveAsXls(document, new List<string>());
            ExcelGroupShape group = Assert.Single(saved.Sheets[0].Groups);
            Assert.Equal(new[] { "Discover", "Represent", "Round-trip", "Validate" },
                group.Children.OfType<ExcelShape>().Select(shape => shape.Text).Where(text => text.Length != 0));
            // The diagram is 600 by 210 points and starts in the third row.
            Assert.Equal(3, group.RowIndex);
            Assert.Equal(600, group.Width.ToPoints(), 0);
            Assert.Equal(210, group.Height.ToPoints(), 0);
        }

        [Fact]
        public void ReadsTheShapesExcelWrites() {
            using LegacyXlsLoadResult objects = ExcelDocument.LoadLegacyXlsWithReport(Corpus("excel-com-generated", "objects.xls"));
            ExcelSheet sheet = objects.Document.Sheets.First(item => item.Shapes.Count != 0);
            Assert.Equal(new[] { "Rectangle", "Text box" }, sheet.Shapes.Select(shape => shape.Text));
            Assert.Equal((OfficeColor.FromRgb(0x15, 0x60, 0x82), OfficeColor.White), (sheet.Shapes[0].Fill!.Color, sheet.Shapes[0].TextRuns[0].Color));
            Assert.True(sheet.Shapes[1].IsTextBox);

            // The text boxes of this workbook lie inside its charts, and its groups hold charts only.
            using LegacyXlsLoadResult charts = ExcelDocument.LoadLegacyXlsWithReport(Corpus("openpreserve-format-corpus", "valid.xls"));
            Assert.All(charts.Document.Sheets, item => Assert.Empty(item.Shapes.Concat<ExcelDrawingObject>(item.Groups)));
        }

        private static string Corpus(string folder, string name) =>
            Path.Combine(AppContext.BaseDirectory, "Documents", "LegacyXlsCorpus", folder, name);

        private static ExcelDocument SaveAsXls(ExcelDocument document, List<string>? messages = null) =>
            ExcelDocument.Load(new MemoryStream(document.ToBytes(new ExcelSaveOptions {
                Format = ExcelFileFormat.Xls,
                LossPolicy = messages == null ? OfficeLossPolicy.Fail : OfficeLossPolicy.Report,
                OnReport = report => messages?.AddRange(report.Diagnostics.Select(item => item.Message))
            })));

        private static XElement Drawing(ExcelDocument document) {
            using var archive = new ZipArchive(new MemoryStream(document.ToBytes()));
            using Stream part = archive.Entries.Single(entry => entry.FullName.StartsWith("xl/drawings/drawing", StringComparison.Ordinal)).Open();
            return XElement.Load(part);
        }

        private static string[] AnchoredNames(ExcelDocument document) => Drawing(document).Elements()
            .Select(anchor => anchor.Descendants(Xdr + "cNvPr").First()).Select(names => names.Parent!.Name.LocalName == "nvGraphicFramePr" ? "chart" : (string)names.Attribute("name")!).ToArray();

        // Where the members of groups lie, as shares of their group.
        private static (double X, double Y, double Width, double Height)[] GroupFrames(ExcelDocument document) => Drawing(document).Descendants(Xdr + "grpSp")
            .SelectMany(group => {
                XElement frame = group.Element(Xdr + "grpSpPr")!.Element(A + "xfrm")!;
                double Value(XElement element, string name) => (double)element.Attribute(name)!;
                XElement origin = frame.Element(A + "chOff")!, extent = frame.Element(A + "chExt")!;
                return group.Elements().Where(member => member.Name != Xdr + "nvGrpSpPr" && member.Name != Xdr + "grpSpPr").Select(member => {
                    XElement place = member.Elements().Select(properties => properties.Element(A + "xfrm")).First(item => item != null)!;
                    return ((Value(place.Element(A + "off")!, "x") - Value(origin, "x")) / Value(extent, "cx"), (Value(place.Element(A + "off")!, "y") - Value(origin, "y")) / Value(extent, "cy"),
                        Value(place.Element(A + "ext")!, "cx") / Value(extent, "cx"), Value(place.Element(A + "ext")!, "cy") / Value(extent, "cy"));
                });
            }).ToArray();
    }
}
