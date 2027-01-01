using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Excel.LegacyXls;
using OfficeIMO.Excel.LegacyXls.Model;
using System.Globalization;
using System.IO.Compression;
using System.Xml.Linq;
using Xunit;

namespace OfficeIMO.Tests {
    /// <summary>Saves text boxes, shapes, connectors, groups and SmartArt as .xls and reads them back.</summary>
    public partial class ExcelLegacyXlsShapes {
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
            Assert.All(charts.Document.Sheets, item => Assert.Empty(item.Shapes));
            Assert.Equal(new[] { 2, 2 }, charts.Document.Sheets.Where(item => item.Groups.Count == 1).Select(item => item.Charts.Count));
        }

        [Theory]
        [InlineData("xls", ExcelFileFormat.Xls)]
        [InlineData("xls", ExcelFileFormat.Xlsb)]
        [InlineData("xlsx", ExcelFileFormat.Xls)]
        [InlineData("xlsx", ExcelFileFormat.Xlsb)]
        [InlineData("xlsb", ExcelFileFormat.Xls)]
        [InlineData("xlsb", ExcelFileFormat.Xlsb)]
        public void LinksFromExcelStayOnTheirDrawings(string extension, ExcelFileFormat format) {
            string[] expected = {
                "RectWeb https://example.com/ External Visit Example", "RectFragment https://example.com/page#part External ", "RectMail mailto:sample@example.com?subject=Hello External ",
                "RectFile notes.txt External ", "RectCell #Target!B2  ", "RectName #GoHere  ", "TealPicture https://example.com/picture External ", "ColumnChart https://example.com/chart External ",
                "StraightLine https://example.com/line External ", "LinkedGroup https://example.com/group External ", "LinkedChild https://example.com/child External "
            };
            using ExcelDocument original = ExcelDocument.Load(Path.Combine(AppContext.BaseDirectory, "Documents", "ExcelPreservationCorpus", "excel-shape-links." + extension));
            Assert.Equal(expected, Links(original));

            // Saving fails when a link has to be left out. The copy has none of the original records.
            // Its links go to a sheet whose name reads like an escaped space, a file with a space and # in its name, and a part that starts with #.
            using ExcelDocument copy = EditPart(original, "xl/drawings/_rels/drawing", relationships => {
                foreach ((string target, string changed) in new[] { ("#Target!B2", "#'Rate%2520Plan'!B2"), ("notes.txt", "My%20notes%231.txt#a%20part"), ("https://example.com/page#part", "https://example.com/page##part") }) {
                    relationships.Elements().Single(item => (string?)item.Attribute("Target") == target).SetAttributeValue("Target", changed);
                }
            });
            using ExcelDocument saved = ExcelDocument.Load(new MemoryStream(copy.ToBytes(new ExcelSaveOptions { Format = format })));
            expected[1] = "RectFragment https://example.com/page##part External ";
            expected[3] = "RectFile My%20notes%231.txt#a%20part External ";
            expected[4] = "RectCell #'Rate%2520Plan'!B2  ";
            Assert.Equal(expected, Links(saved));
        }

        [Fact]
        public void LinkWhoseTextIsLongerThanItsRecordIsNotRead() {
            byte[] record = new byte[40];
            record[24] = 2; // The version of the link.
            record[28] = 0x10; // It has a text to show.
            BitConverter.GetBytes(0x3fffffff).CopyTo(record, 32);

            Assert.False(OfficeIMO.Excel.LegacyXls.Biff.BiffHyperlinkReader.TryRead(record, out _));
        }

        [Fact]
        public void ChartsFromExcelKeepTheirAutomaticTitleAndPlacementAndTheSheetItsPaper() {
            using ExcelDocument document = ExcelDocument.Load(Path.Combine(AppContext.BaseDirectory, "Documents", "ExcelPreservationCorpus", "excel-shape-links.xls"));
            using var archive = new ZipArchive(new MemoryStream(document.ToBytes()));
            XElement Read(string name) {
                using Stream part = archive.Entries.Single(entry => entry.FullName.EndsWith(name, StringComparison.Ordinal)).Open();
                return XElement.Load(part);
            }

            XElement chart = Read("charts/chart1.xml").Elements().Single(item => item.Name.LocalName == "chart");
            XElement title = chart.Elements().First();
            Assert.Equal("title", title.Name.LocalName);
            Assert.DoesNotContain(title.Elements(), item => item.Name.LocalName == "tx");
            Assert.Equal("0", (string?)chart.Elements().Single(item => item.Name.LocalName == "autoTitleDeleted").Attribute("val"));
            Assert.True(Assert.Single(document.Sheets[0].Charts).TryGetSnapshot(out ExcelChartInfo snapshot));
            Assert.Equal("Count", snapshot.Title);
            XElement anchor = Read("drawings/drawing1.xml").Elements().Single(item => item.Descendants(Xdr + "graphicFrame").Any());
            Assert.Equal((Xdr + "twoCellAnchor", "twoCell"), (anchor.Name, (string?)anchor.Attribute("editAs")));
            // Page settings that name no paper mean Letter, and this sheet leaves the paper to the printer.
            Assert.DoesNotContain(Read("worksheets/sheet1.xml").Elements(), item => item.Name.LocalName == "pageSetup");
        }

        [Fact]
        public void AutomaticChartLinesAndConnectorsAreStoredAsExcelStoresThem() {
            using ExcelDocument document = ExcelDocument.Load(Path.Combine(AppContext.BaseDirectory, "Documents", "ExcelPreservationCorpus", "excel-shape-links.xlsx"));
            using LegacyXlsLoadResult saved = ExcelDocument.LoadLegacyXlsWithReport(new MemoryStream(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls })));

            Assert.All(saved.Workbook.ChartRecords.Select(record => record.LineFormat).Where(line => line is { Style: not 5 }), line => Assert.Equal(0, line!.Weight));
            LegacyXlsDrawingShape connector = Assert.Single(saved.Workbook.DrawingRecords.SelectMany(record => record.ShapeEntries), shape => shape.ShapeType == 32);
            Assert.Contains(saved.Workbook.DrawingRecords.Where(record => record.ShapeEntries.Contains(connector)).SelectMany(record => record.ShapeProperties),
                item => item.Property.PropertyId == 0x0303 && item.Property.Value == 0U);
        }

        [Fact]
        public void LinksTheFormatCannotHoldAreReported() {
            using ExcelDocument source = ExcelDocument.Create();
            ExcelSheet sheet = source.AddSheet("Data");
            foreach (string name in new[] { "Hover", "Missing", "Words" }) sheet.AddShape("B2:D6", new ExcelShapeOptions { Name = name, Text = name });
            using ExcelDocument document = EditDrawing(source, drawing => {
                XElement[] names = drawing.Descendants(Xdr + "cNvPr").ToArray();
                XNamespace r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
                names[0].AddFirst(new XElement(A + "hlinkHover", new XAttribute(r + "id", string.Empty)));
                names[1].AddFirst(new XElement(A + "hlinkClick", new XAttribute(r + "id", string.Empty), new XAttribute("action", "ppaction://noaction")));
                drawing.Descendants(A + "rPr").Last().Add(new XElement(A + "hlinkClick", new XAttribute(r + "id", string.Empty)));
            });

            var messages = new List<string>();
            using ExcelDocument saved = SaveAsXls(document, messages);

            Assert.Empty(Links(saved));
            Assert.Equal(3, saved.Sheets[0].Shapes.Count);
            string report = string.Join(" ", messages);
            Assert.All(new[] { "pointer is over", "'Missing'", "links on words" }, part => Assert.Contains(part, report, StringComparison.Ordinal));
        }

        [Fact]
        public void TextAndOutlinesOutsideTheUsualRangeAreKeptOrReported() {
            using ExcelDocument source = ExcelDocument.Create();
            ExcelSheet sheet = source.AddSheet("Data");
            sheet.AddShape("B2:D6", new ExcelShapeOptions { Name = "Round", ShapeType = OfficePresetShapeType.FlowChartAlternateProcess, Fill = OfficeShapeFill.Solid(Red) });
            sheet.AddShape("F2:H6", new ExcelShapeOptions { Name = "Text", TextRuns = new[] { new ExcelRichTextRun("double") { FontSize = OfficeLength.Points(4000) } } });
            using ExcelDocument document = EditDrawing(source, drawing => {
                XElement preset = drawing.Descendants(A + "prstGeom").First(), run = drawing.Descendants(A + "r").Single();
                preset.ReplaceNodes(new XElement(A + "avLst", new XElement(A + "gd", new XAttribute("name", "adj"), new XAttribute("fmla", "val 30000"))));
                run.Element(A + "rPr")!.Attribute("u")?.Remove();
                XElement properties = run.Parent!.Element(A + "pPr") ?? new XElement(A + "pPr");
                if (properties.Parent == null) run.Parent.AddFirst(properties);
                properties.Add(new XElement(A + "defRPr", new XAttribute("u", "dbl")));
            });

            var messages = new List<string>();
            using ExcelDocument saved = SaveAsXls(document, messages);

            Assert.Contains(messages, message => message.Contains("409", StringComparison.Ordinal));
            XElement[] shapes = Drawing(saved).Descendants(Xdr + "sp").ToArray();
            // A corner takes 30% of the shorter side, so the outline starts that far from the left.
            XElement path = shapes[0].Descendants(A + "path").Single(), size = shapes[0].Descendants(A + "ext").First();
            double width = (double)size.Attribute("cx")!, height = (double)size.Attribute("cy")!;
            Assert.Equal(0.3, (double)path.Descendants(A + "pt").First().Attribute("x")! / (double)path.Attribute("w")! * width / Math.Min(width, height), 3);
            XElement format = shapes[1].Descendants(A + "rPr").Single();
            Assert.Equal((40900, "dbl"), ((int)format.Attribute("sz")!, (string)format.Attribute("u")!));
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void TurnsAndPatternsMatchAFileFromExcel(bool saveAgain) {
            using ExcelDocument original = ExcelDocument.Load(Path.Combine(AppContext.BaseDirectory, "Documents", "ExcelPreservationCorpus", "excel-shape-transforms.xls"));
            using ExcelDocument? converted = saveAgain ? ExcelDocument.Load(new MemoryStream(original.ToBytes())) : null;
            using ExcelDocument? saved = converted == null ? null : SaveAsXls(converted, new List<string>());
            ExcelDocument document = saved ?? original;

            // Excel shows the same turns and flips as in the .xlsx file it was made from, which the names repeat.
            XElement[] shapes = Drawing(document).Descendants(Xdr + "sp").ToArray();
            string[] turns = shapes.Select(shape => (Name: (string)shape.Descendants(Xdr + "cNvPr").Single().Attribute("name")!, Transform: shape.Descendants(A + "xfrm").Single()))
                .Select(shape => $"{shape.Name} {((int?)shape.Transform.Attribute("rot") ?? 0) / 60000} {(string?)shape.Transform.Attribute("flipH") ?? "0"}{(string?)shape.Transform.Attribute("flipV") ?? "0"}").ToArray();
            Assert.Equal(new[] {
                "Plain 0 00", "Rotate90 90 00", "Rotate30 30 00", "FlipH90 90 10", "FlipH30 30 10", "FlipV30 30 01", "FlipHV30 30 11", "GroupedFlipH30 30 10", "GroupMarker 0 00",
                "Trellis 0 00", "WideUpwardDiagonal 0 00", "50Percent 0 00"
            }, turns);
            XElement[] patterns = shapes.SelectMany(shape => shape.Descendants(A + "pattFill")).ToArray();
            Assert.Equal(new[] { "trellis", "wdUpDiag", "pct50" }, patterns.Select(pattern => (string)pattern.Attribute("prst")!));
            Assert.All(patterns, pattern => Assert.Equal(new[] { "FF0000", "FFFF00" }, pattern.Descendants(A + "srgbClr").Select(color => (string)color.Attribute("val")!)));
        }

        // Excel turns a shape with one flip the other way, so an arrow that points up has a stored rotation of -90 degrees.
        [Theory]
        [InlineData(true, false, -90)]
        [InlineData(false, true, -90)]
        [InlineData(true, true, 90)]
        public void ATurnedAndFlippedShapeStoresItsRotationAsExcelDoes(bool horizontal, bool vertical, int stored) {
            using ExcelDocument source = ExcelDocument.Create();
            source.AddSheet("Data").AddShape("B2:D6", new ExcelShapeOptions { ShapeType = OfficePresetShapeType.RightArrow, Rotation = 90 });
            using ExcelDocument document = EditDrawing(source, drawing => {
                XElement transform = drawing.Descendants(A + "xfrm").Single();
                transform.SetAttributeValue("flipH", horizontal);
                transform.SetAttributeValue("flipV", vertical);
            });
            byte[] file = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls });
            Assert.True(Find(file, new byte[] { 0x04, 0x00, 0x00, 0x00 }.Concat(BitConverter.GetBytes((short)stored)).ToArray()) > 0);
            using ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(file));
            Assert.Equal(90D, loaded.Sheets[0].Shapes[0].Rotation);
        }

        [Fact]
        public void AWhiteChartAreaUsesThePalette() {
            using ExcelDocument document = ExcelDocument.Create();
            document.AddSheet("Data").AddChart(OfficeChartType.Line, new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("S", new[] { 1D, 3D }) }));
            byte[] file = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls });
            // Every solid white area, whose color index must not be one of the eight in front of the palette.
            byte[] area = { 0x0A, 0x10, 16, 0, 0xFF, 0xFF, 0xFF, 0, 0xFF, 0xFF, 0xFF, 0, 1, 0, 0, 0 };
            Assert.True(file[Find(file, area) + area.Length] >= 8);
        }

        [Fact]
        public void ShapesFarDownAWorksheetKeepTheirPlaceInTheGroup() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            var options = new ExcelShapeOptions { Width = OfficeLength.Points(40), Height = OfficeLength.Points(20), Fill = OfficeShapeFill.Solid(Red) };
            sheet.GroupShapes(new ExcelDrawingObject[] {
                sheet.AddShape(OfficeLength.Points(20), OfficeLength.Points(200000), options), sheet.AddShape(OfficeLength.Points(100), OfficeLength.Points(200060), options)
            }, "Far");
            var frames = GroupFrames(document);
            using ExcelDocument saved = SaveAsXls(document);
            Assert.Equal(frames.Length, GroupFrames(saved).Length);
            Assert.All(frames.Zip(GroupFrames(saved), (before, after) => (before, after)), pair => {
                Assert.Equal(pair.before.Y, pair.after.Y, 2);
                Assert.Equal(pair.before.Height, pair.after.Height, 2);
            });
        }

        // The format has a text direction for quarter turns. Excel keeps other text upright, and turns text upside down with a vertical flip.
        [Theory]
        [InlineData(90, false, true, 3)]
        [InlineData(270, true, true, 2)]
        [InlineData(90, false, false, 2)]
        [InlineData(45, false, true, null)]
        [InlineData(180, false, true, null)]
        public void TextTurnsWithItsShapeByAQuarter(int rotation, bool flipHorizontal, bool keepVertical, int? direction) {
            using ExcelDocument document = ExcelDocument.Create();
            document.AddSheet("Data").AddShape("B2:F12", new ExcelShapeOptions { Text = "Go", Rotation = rotation, HorizontalFlip = flipHorizontal, VerticalFlip = !keepVertical, TextVerticalAlignment = OfficeTextVerticalAlignment.Bottom });
            var messages = new List<string>();
            using ExcelDocument saved = SaveAsXls(document, direction == null ? messages : null);
            LegacyXlsDrawingTextObject text = LegacyXlsWorkbook.Load(new MemoryStream(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls, LossPolicy = OfficeLossPolicy.Report })))
                .DrawingRecords.Select(record => record.TextObject).Single(item => item != null)!;
            Assert.Equal(direction ?? 0, (int)text.Rotation);
            // The text starts at the left and lies at the bottom. In the old format, turned text has the sides of the shape for these.
            Assert.Equal(direction switch { 2 => (3, 3), 3 => (1, 1), _ => (1, 3) }, ((int)text.HorizontalAlignment, (int)text.VerticalAlignment));
            Assert.Equal(direction == null, messages.Any(message => message.Contains("upright", StringComparison.Ordinal)));
            XElement body = Drawing(saved).Descendants(A + "bodyPr").Single();
            Assert.Equal((direction == null ? "1" : null, "b"), ((string?)body.Attribute("upright"), (string?)body.Attribute("anchor")));
        }

        [Fact]
        public void PresetShapesKeepTheirProportions() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.AddShape("B2:F6", new ExcelShapeOptions { Name = "Long", ShapeType = OfficePresetShapeType.RightArrow });
            sheet.AddShape("B8:F12", new ExcelShapeOptions { Name = "Plain", ShapeType = OfficePresetShapeType.RightArrow });
            using ExcelDocument adjusted = EditDrawing(document, drawing => drawing.Descendants(A + "avLst").First().Add(
                new XElement(A + "gd", new XAttribute("name", "adj1"), new XAttribute("fmla", "val 30000")),
                new XElement(A + "gd", new XAttribute("name", "adj2"), new XAttribute("fmla", "val 120000"))));
            using ExcelDocument saved = SaveAsXls(adjusted);
            // The old format measures the head along the arrow, so the plain arrow needs a value there to look the same.
            (string Preset, Dictionary<string, double> Values)[] shapes = Drawing(saved).Descendants(A + "prstGeom").Select(shape => ((string)shape.Attribute("prst")!,
                shape.Descendants(A + "gd").ToDictionary(guide => (string)guide.Attribute("name")!, guide => double.Parse(((string)guide.Attribute("fmla")!).Substring(4), CultureInfo.InvariantCulture)))).ToArray();
            Assert.Equal(new[] { "rightArrow", "rightArrow" }, shapes.Select(shape => shape.Preset));
            Assert.InRange(shapes[0].Values["adj1"], 29900, 30100);
            Assert.InRange(shapes[0].Values["adj2"], 119000, 121000);
            Assert.InRange(shapes[1].Values.TryGetValue("adj2", out double head) ? head : 50000, 49500, 50500);
        }

        // Excel doesn't open a workbook with a preset that has only some of its adjustments.
        [Fact]
        public void EveryPresetHasAllOfItsAdjustmentsOrNone() {
            var complete = new Dictionary<string, string>();
            foreach (string name in "foldedCorner roundRect plaque bracketPair triangle moon parallelogram octagon plus cube donut sun homePlate chevron can star4 star8 star16 star24 star32 bevel leftBracket rightBracket bracePair".Split(' ')) complete.Add(name, "adj");
            foreach (string name in "rightArrow leftArrow upArrow downArrow leftRightArrow upDownArrow stripedRightArrow notchedRightArrow wedgeRectCallout wedgeEllipseCallout cloudCallout wave doubleWave leftBrace rightBrace".Split(' ')) complete.Add(name, "adj1 adj2");
            complete.Add("hexagon", "adj vf");
            complete.Add("wedgeRoundRectCallout", "adj1 adj2 adj3");
            foreach (string name in "callout3 accentCallout3 borderCallout3 accentBorderCallout3".Split(' ')) complete.Add(name, "adj1 adj2 adj3 adj4 adj5 adj6 adj7 adj8");

            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            int row = 1;
            foreach (OfficePresetShapeType type in Enum.GetValues(typeof(OfficePresetShapeType))) {
                sheet.AddShape(row, 1, new ExcelShapeOptions { ShapeType = type, Width = OfficeLength.Points(90), Height = OfficeLength.Points(60) });
                row += 5;
            }
            using ExcelDocument adjusted = EditDrawing(document, drawing => {
                foreach (XElement geometry in drawing.Descendants(A + "prstGeom")) {
                    string names = complete.TryGetValue((string)geometry.Attribute("prst")!, out string? all) ? all : "adj1";
                    geometry.Element(A + "avLst")!.Add(new XElement(A + "gd", new XAttribute("name", names.Contains("adj2") ? "adj2" : names.Split(' ')[0]), new XAttribute("fmla", "val 30000")));
                }
            });
            using ExcelDocument saved = SaveAsXls(adjusted, new List<string>());
            Dictionary<string, string> found = Drawing(saved).Descendants(A + "prstGeom").Where(geometry => geometry.Descendants(A + "gd").Any())
                .ToDictionary(geometry => (string)geometry.Attribute("prst")!, geometry => string.Join(" ", geometry.Descendants(A + "gd").Select(guide => (string)guide.Attribute("name")!)));
            Assert.Equal(complete.OrderBy(pair => pair.Key, StringComparer.Ordinal), found.OrderBy(pair => pair.Key, StringComparer.Ordinal));
        }

        [Fact]
        public void EveryPresetHasTheDefaultAdjustmentsOfTheFormat() {
            var expected = new Dictionary<string, string> {
                ["adj=50000"] = "triangle homePlate chevron moon diagStripe",
                ["adj=25000"] = "parallelogram trapezoid donut cube can sun plus",
                ["adj1=25000 adj2=25000"] = "nonIsoscelesTrapezoid",
                ["hf=105146 vf=110557"] = "pentagon",
                ["adj=25000 vf=115470"] = "hexagon",
                ["hf=102572 vf=105210"] = "heptagon",
                ["adj=29289"] = "octagon",
                ["vf=105146"] = "decagon",
                ["adj=12500"] = "star4 bevel verticalScroll horizontalScroll",
                ["adj=19098 hf=105146 vf=110557"] = "star5",
                ["adj=28868 hf=115470"] = "star6",
                ["adj=34601 hf=102572 vf=105210"] = "star7",
                ["adj=37500"] = "star8 star12 star16 star24 star32",
                ["adj=42533 hf=105146"] = "star10",
                ["adj=16667"] = "roundRect round1Rect snip1Rect plaque foldedCorner bracketPair",
                ["adj1=16667 adj2=0"] = "round2SameRect round2DiagRect snip2SameRect",
                ["adj1=16667 adj2=16667"] = "snipRoundRect",
                ["adj1=0 adj2=16667"] = "snip2DiagRect",
                ["adj=100000"] = "teardrop",
                ["adj1=0 adj2=16200000"] = "pie",
                ["adj1=10800000 adj2=0 adj3=25000"] = "blockArc",
                ["adj=18750"] = "noSmoking",
                ["adj1=50000 adj2=50000"] = "rightArrow leftArrow upArrow downArrow stripedRightArrow notchedRightArrow leftRightArrow upDownArrow corner bentConnector4 curvedConnector4",
                ["adj1=25000 adj2=25000 adj3=25000"] = "bentUpArrow leftUpArrow leftRightUpArrow",
                ["adj1=22500 adj2=22500 adj3=22500"] = "quadArrow",
                ["adj1=25000 adj2=25000 adj3=25000 adj4=64977"] = "leftArrowCallout rightArrowCallout upArrowCallout downArrowCallout",
                ["adj1=25000 adj2=25000 adj3=25000 adj4=48123"] = "leftRightArrowCallout upDownArrowCallout",
                ["adj1=18515 adj2=18515 adj3=18515 adj4=48123"] = "quadArrowCallout",
                ["adj1=25000 adj2=25000 adj3=25000 adj4=43750"] = "bentArrow",
                ["adj1=25000 adj2=25000 adj3=25000 adj4=43750 adj5=75000"] = "uturnArrow",
                ["adj1=12500 adj2=1142319 adj3=20457681 adj4=10800000 adj5=12500"] = "circularArrow",
                ["adj1=12500 adj2=-1142319 adj3=1142319 adj4=10800000 adj5=12500"] = "leftCircularArrow",
                ["adj1=12500 adj2=1142319 adj3=20457681 adj4=11942319 adj5=12500"] = "leftRightCircularArrow",
                ["adj1=25000 adj2=50000 adj3=25000"] = "curvedRightArrow curvedLeftArrow curvedUpArrow curvedDownArrow",
                ["adj1=25000 adj2=16667"] = "swooshArrow",
                ["adj=4653"] = "smileyFace",
                ["adj1=12500"] = "frame",
                ["adj1=33333 adj2=33333"] = "halfFrame",
                ["adj1=2700000 adj2=16200000"] = "chord",
                ["adj1=16200000 adj2=0"] = "arc",
                ["adj=8333"] = "leftBracket rightBracket bracePair",
                ["adj1=8333 adj2=50000"] = "leftBrace rightBrace",
                ["adj1=50000"] = "bentConnector3 curvedConnector3",
                ["adj1=50000 adj2=50000 adj3=50000"] = "bentConnector5 curvedConnector5",
                ["adj1=18750 adj2=-8333 adj3=112500 adj4=-38333"] = "callout1 accentCallout1 borderCallout1 accentBorderCallout1",
                ["adj1=18750 adj2=-8333 adj3=18750 adj4=-16667 adj5=112500 adj6=-46667"] = "callout2 accentCallout2 borderCallout2 accentBorderCallout2",
                ["adj1=18750 adj2=-8333 adj3=18750 adj4=-16667 adj5=100000 adj6=-16667 adj7=112963 adj8=-8333"] = "callout3 accentCallout3 borderCallout3 accentBorderCallout3",
                ["adj1=-20833 adj2=62500"] = "wedgeRectCallout wedgeEllipseCallout cloudCallout",
                ["adj1=-20833 adj2=62500 adj3=16667"] = "wedgeRoundRectCallout",
                ["adj1=16667 adj2=50000"] = "ribbon ribbon2",
                ["adj1=25000 adj2=50000 adj3=12500"] = "ellipseRibbon ellipseRibbon2",
                ["adj1=50000 adj2=50000 adj3=16667"] = "leftRightRibbon",
                ["adj1=12500 adj2=0"] = "wave",
                ["adj1=6250 adj2=0"] = "doubleWave",
                ["adj1=15000 adj2=3526"] = "gear6",
                ["adj1=10000 adj2=1763"] = "gear9",
                ["adj1=23520"] = "mathPlus mathMinus mathMultiply",
                ["adj1=23520 adj2=5880 adj3=11760"] = "mathDivide",
                ["adj1=23520 adj2=11760"] = "mathEqual",
                ["adj1=23520 adj2=6600000 adj3=11760"] = "mathNotEqual",
            };
            Dictionary<string, string> byPreset = expected.SelectMany(pair => pair.Value.Split(' ').Select(preset => (preset, pair.Key))).ToDictionary(item => item.preset, item => item.Key);
            Assert.All(Enum.GetValues(typeof(OfficePresetShapeType)).Cast<OfficePresetShapeType>().Select(type => ExcelOpenXmlValueTypeExtensions.ToOpenXmlToken(type)), preset =>
                Assert.Equal((preset, byPreset.TryGetValue(preset, out string? adjustments) ? adjustments : string.Empty),
                    (preset, string.Join(" ", OfficeShapePresets.GetDefaultAdjustments(preset).Select(item => item.Key + "=" + item.Value.ToString(CultureInfo.InvariantCulture))))));
        }

        [Fact]
        public void LinesTakeWhatTheyDontSetFromTheTheme() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.AddShape("B2:D6", new ExcelShapeOptions());
            sheet.AddShape("F2:H6", new ExcelShapeOptions());
            sheet.AddShape("J2:L6", new ExcelShapeOptions());
            using ExcelDocument styled = EditDrawing(document, drawing => {
                XElement[] shapes = drawing.Descendants(Xdr + "sp").ToArray();
                foreach (XElement shape in shapes) {
                    shape.Descendants(A + "ln").Remove();
                    XElement Reference(string name, string index) => new(A + name, new XAttribute("idx", index), new XElement(A + "schemeClr", new XAttribute("val", "accent1")));
                    shape.Element(Xdr + "spPr")!.AddAfterSelf(new XElement(Xdr + "style", Reference("lnRef", shape == shapes[2] ? "2" : "1"), Reference("fillRef", "0"), Reference("effectRef", "0"),
                        new XElement(A + "fontRef", new XAttribute("idx", "minor"))));
                }
                shapes[1].Element(Xdr + "spPr")!.Add(new XElement(A + "ln", new XAttribute("w", "0"), new XElement(A + "prstDash", new XAttribute("val", "solid"))));
            });
            using ExcelDocument themed = EditPart(styled, "xl/theme/theme1.xml", theme => {
                XElement line = theme.Descendants(A + "lnStyleLst").Single().Elements().First();
                line.SetAttributeValue("w", "38100");
                line.Element(A + "prstDash")!.SetAttributeValue("val", "dash");
                ((XElement)line.NextNode!).Element(A + "solidFill")!.ReplaceWith(new XElement(A + "noFill"));
            });
            using ExcelDocument saved = SaveAsXls(themed, new List<string>());
            XElement[] lines = Drawing(saved).Descendants(A + "ln").ToArray();
            Assert.NotNull(lines[2].Element(A + "noFill"));
            Assert.Equal(new[] { ("38100", "dash"), ("0", null) }, lines.Take(2)
                .Select(line => ((string)line.Attribute("w")!, (string?)line.Element(A + "prstDash")?.Attribute("val"))));
        }

        [Theory]
        [InlineData("phClr", 100000, true)]
        [InlineData("accent1", 0, false)]
        public void ShadowIsReportedWhenItsColorIsUnknown(string color, int alpha, bool isReported) {
            using ExcelDocument document = ExcelDocument.Create();
            document.AddSheet("Data").AddShape("B2:D6", new ExcelShapeOptions());
            using ExcelDocument shaded = EditDrawing(document, drawing => drawing.Descendants(Xdr + "spPr").Single().Add(new XElement(A + "effectLst",
                new XElement(A + "outerShdw", new XAttribute("dist", "38100"), new XElement(A + "schemeClr", new XAttribute("val", color),
                    new XElement(A + "alpha", new XAttribute("val", alpha)))))));
            var reported = new List<string>();
            using ExcelDocument saved = SaveAsXls(shaded, reported);
            Assert.Equal(isReported, reported.Any(message => message.Contains("shadows with colors")));
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void UprightTextOfATurnedFreeformIsDrawnUpright(bool isUpright) {
            using ExcelDocument document = ExcelDocument.Create();
            document.AddSheet("Data").AddShape("C4:F12", new ExcelShapeOptions { Rotation = 30, Text = "Level" });
            using ExcelDocument freeform = EditDrawing(document, drawing => {
                XElement shape = drawing.Descendants(Xdr + "sp").Single();
                XElement Point(string name, int x, int y) => new(A + name, new XElement(A + "pt", new XAttribute("x", x), new XAttribute("y", y)));
                shape.Descendants(A + "prstGeom").Single().ReplaceWith(new XElement(A + "custGeom", new XElement(A + "avLst"), new XElement(A + "pathLst",
                    new XElement(A + "path", new XAttribute("w", 100), new XAttribute("h", 100), Point("moveTo", 0, 0), Point("lnTo", 100, 0), Point("lnTo", 100, 100), new XElement(A + "close")))));
                if (isUpright) shape.Descendants(A + "bodyPr").Single().SetAttributeValue("upright", "1");
            });
            OfficeImageExportResult image = freeform.Sheets[0].Range("A1:H16").ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Svg });
            XElement text = XDocument.Load(new MemoryStream(image.Bytes)).Descendants().First(element => element.Name.LocalName == "text" && element.Value.Contains("Level", StringComparison.Ordinal));
            Assert.Equal(isUpright, text.AncestorsAndSelf().All(element => element.Attribute("transform") is not { } transform || !transform.Value.Contains("rotate", StringComparison.Ordinal) && !transform.Value.Contains("0.5", StringComparison.Ordinal)));
        }

        // The old format has these shapes too, but its trapezoid is wide at the top and its arc fills the frame.
        [Theory]
        [InlineData(OfficePresetShapeType.Trapezoid)]
        [InlineData(OfficePresetShapeType.Arc)]
        public void DefaultTrapezoidsAndArcsKeepTheirOutline(OfficePresetShapeType type) {
            using ExcelDocument document = ExcelDocument.Create();
            document.AddSheet("Data").AddShape("B2:F12", new ExcelShapeOptions { ShapeType = type });
            using ExcelDocument saved = SaveAsXls(document, new List<string>());
            (double X, double Y) first = FirstPoint(saved);
            if (type == OfficePresetShapeType.Trapezoid) Assert.True(first.X > 0.05 && first.Y < 0.001);
            else Assert.True(Math.Abs(first.X - 0.5) < 0.001 && first.Y < 0.001);

            using ExcelDocument plain = ExcelDocument.Create();
            plain.AddSheet("Data").AddShape("B2:F12", new ExcelShapeOptions());
            byte native = type == OfficePresetShapeType.Trapezoid ? (byte)8 : (byte)19;
            using ExcelDocument read = LoadPatched(plain, new byte[] { 0x12, 0x00, 0x0a, 0xf0 }, new byte[] { (byte)(native << 4 | 2), (byte)(native >> 4), 0x0a, 0xf0 });
            Assert.Equal((0D, 0D), FirstPoint(read));

            static (double X, double Y) FirstPoint(ExcelDocument document) {
                XElement path = Drawing(document).Descendants(A + "path").First(), point = path.Descendants(A + "pt").First();
                return ((double)point.Attribute("x")! / (double)path.Attribute("w")!, (double)point.Attribute("y")! / (double)path.Attribute("h")!);
            }
        }

        // Excel measures the rotation of a drawing with one flip the other way round, so it anchors these four angles around another frame.
        [Theory]
        [InlineData(45, false)]
        [InlineData(135, true)]
        [InlineData(225, false)]
        [InlineData(315, true)]
        public void AFlippedShapeKeepsItsFrameAtTheAnglesBetweenQuarterTurns(int rotation, bool isWide) {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            var options = new ExcelShapeOptions { ShapeType = OfficePresetShapeType.RightArrow, Rotation = rotation, HorizontalFlip = true, Width = OfficeLength.Points(110), Height = OfficeLength.Points(50) };
            sheet.AddShape(5, 5, options);
            options.HorizontalFlip = false;
            sheet.AddShape(25, 5, options).HorizontalFlip = true;
            Assert.All(Drawing(document).Descendants(Xdr + "ext"), anchor => Assert.Equal(isWide, (long)anchor.Attribute("cx")! < (long)anchor.Attribute("cy")!));
            using ExcelDocument saved = SaveAsXls(document);
            Assert.All(saved.Sheets[0].Shapes, shape => Assert.Equal((110D, 50D), (Math.Round(shape.Width.ToPoints()), Math.Round(shape.Height.ToPoints()))));
            Assert.All(Drawing(saved).Descendants(A + "gd").Where(guide => (string)guide.Attribute("name")! == "adj2"),
                guide => Assert.InRange(int.Parse(((string)guide.Attribute("fmla")!).Substring(4), CultureInfo.InvariantCulture), 49000, 51000));
        }

        [Fact]
        public void TextKeepsWholeCharactersAndTheFormatOfItsListLevel() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            // One record holds 4,111 characters, so the emoji lies on its limit.
            string text = new string('a', 4110) + "\U0001F600b";
            sheet.AddShape("B2:F12", new ExcelShapeOptions { Text = text });
            sheet.AddShape("H2:L12", new ExcelShapeOptions { Text = "Item" });
            using ExcelDocument listed = EditDrawing(document, drawing => {
                XElement body = drawing.Descendants(Xdr + "txBody").Last();
                body.Descendants(A + "pPr").Remove();
                body.Element(A + "lstStyle")!.Add(new XElement(A + "lvl1pPr", new XAttribute("algn", "r"), new XAttribute("marL", "342900"),
                    new XElement(A + "buChar", new XAttribute("char", "•")), new XElement(A + "defRPr", new XAttribute("cap", "all"))));
            });
            var messages = new List<string>();
            using ExcelDocument saved = SaveAsXls(listed, messages);
            Assert.Equal(new[] { text, "• Item" }, saved.Sheets[0].Shapes.Select(shape => shape.Text));
            Assert.Equal("r", (string)Drawing(saved).Descendants(A + "pPr").Last().Attribute("algn")!);
            Assert.Contains(messages, message => message.Contains("indents", StringComparison.Ordinal));
            Assert.Contains(messages, message => message.Contains("text effects", StringComparison.Ordinal) || message.Contains("capital", StringComparison.Ordinal));
        }

        // A save to another format brings the time, the properties and the dimension up to date, which is no edit of the shapes.
        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void ShapesFromExcelStayAsTheyAreAfterSavesInAnotherFormat(bool repeats) {
            byte[] original = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Documents", "ExcelPreservationCorpus", "excel-shape-transforms.xls"));
            using ExcelDocument document = ExcelDocument.Load(new MemoryStream(original));
            document.Sheets[0].Cell(30, 1).Value("Changed");
            if (repeats) {
                // The later saves open the package again, and it holds only whole seconds of the time before.
                string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
                try {
                    document.Save(path);
                    document.Sheets[0].Cell(31, 1).Value("Changed");
                    document.Save(path);
                    document.Sheets[0].Cell(32, 1).Value("Changed");
                    document.Save(path, new ExcelSaveOptions { FastPackageWriter = false });
                }
                finally { File.Delete(path); }
            } else {
                document.ToBytes();
            }
            byte[] saved = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls });
            // The DrawingML that Excel keeps beside a shape is only there while its records are untouched.
            int package = Find(original, new byte[] { (byte)'P', (byte)'K', 3, 4 });
            Find(saved, original.AsSpan(package, 200).ToArray());
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void CommentsFromExcelStayBesideFormControls(bool hasControl) {
            using ExcelDocument document = ExcelDocument.Create();
            document.AddSheet("Data").Cell(1, 1).Value("A");
            document.Sheets[0].SetLegacyComment(1, 1, "Kept", "Reviewer", visible: false);
            using ExcelDocument edited = EditPart(document, ".vml", vml => {
                XNamespace v = "urn:schemas-microsoft-com:vml", x = "urn:schemas-microsoft-com:office:excel";
                XElement note = vml.Elements(v + "shape").Single();
                note.SetAttributeValue("style", "position:absolute;margin-left:11pt;margin-top:74pt;width:104pt;height:45pt;z-index:1;visibility:hidden");
                note.SetAttributeValue("fillcolor", "infoBackground [80]");
                note.SetAttributeValue("strokecolor", "none [81]");
                if (hasControl) note.AddAfterSelf(new XElement(v + "shape", new XAttribute("id", "Check"), new XElement(x + "ClientData", new XAttribute("ObjectType", "Checkbox"))));
            });
            var messages = new List<string>();
            using ExcelDocument saved = SaveAsXls(edited, hasControl ? messages : null);
            Assert.Equal("Kept", Assert.Single(saved.Sheets[0].GetComments()).Text);
            Assert.Equal(hasControl, messages.Any(message => message.Contains("form controls", StringComparison.Ordinal)));
        }

        [Fact]
        public void AGradientFromACornerStartsThere() {
            using ExcelDocument document = ExcelDocument.Create();
            document.AddSheet("Data").AddShape("B2:F12", new ExcelShapeOptions {
                Fill = OfficeShapeFill.PathGradient(OfficeGradientPathShape.Rectangle, new[] { new OfficeGradientStop(0, Red), new OfficeGradientStop(1, Yellow) })
            });
            using ExcelDocument corner = EditDrawing(document, drawing => {
                XElement path = drawing.Descendants(A + "path").Single();
                path.Elements().Remove();
                path.Add(new XElement(A + "fillToRect", new XAttribute("r", "100000"), new XAttribute("b", "100000")));
            });
            using ExcelDocument saved = SaveAsXls(corner, new List<string>());
            Assert.True(OfficeRasterImageDecoder.TryDecode(saved.Sheets[0].Shapes[0].Fill!.ImageBytes!, out OfficeRasterImage? image));
            Assert.InRange(image!.GetPixel(0, 0).G, 30, 40);
            Assert.InRange(image.GetPixel(image.Width - 1, image.Height - 1).G, 220, 230);
            // Halfway, Excel shows the mean of the light of both colors, which is brighter than the mean of their values.
            Assert.InRange(image.GetPixel(image.Width / 2, 0).G, 160, 172);
        }

        [Fact]
        public void ARectangularGradientBecomesAPictureOfRectangles() {
            using ExcelDocument document = ExcelDocument.Create();
            document.AddSheet("Data").AddShape("B2:F12", new ExcelShapeOptions {
                Fill = OfficeShapeFill.PathGradient(OfficeGradientPathShape.Rectangle, new[] { new OfficeGradientStop(0, Red), new OfficeGradientStop(1, Yellow) })
            });
            using ExcelDocument saved = SaveAsXls(document, new List<string>());
            Assert.True(OfficeRasterImageDecoder.TryDecode(saved.Sheets[0].Shapes[0].Fill!.ImageBytes!, out OfficeRasterImage? image));
            // Along one side of a rectangle the color stays the same.
            Assert.Equal(image!.GetPixel(image.Width / 4, image.Height / 2), image.GetPixel(image.Width / 4, image.Height / 4 + 1));
            Assert.NotEqual(image.GetPixel(image.Width / 2, image.Height / 2), image.GetPixel(image.Width / 4, image.Height / 2));
        }

        [Theory]
        [InlineData(40, 0D)]
        [InlineData(2, 0.2)]
        public void ReadsGradientsWithAFocus(int count, double start) {
            using ExcelDocument document = ExcelDocument.Create();
            document.AddSheet("Data").AddShape("B2:D6", new ExcelShapeOptions { Fill = OfficeShapeFill.LinearGradient(0, Enumerable.Range(0, count)
                .Select(index => new OfficeGradientStop(start + (1 - 2 * start) * index / (count - 1), index == 0 ? Red : index == count - 1 ? Yellow : OfficeColor.White)).ToArray()) });
            using ExcelDocument loaded = LoadPatched(document, new byte[] { 0x8C, 0x01, 0, 0, 0, 0 }, new byte[] { 0x8C, 0x01, 50, 0, 0, 0 });
            IReadOnlyList<OfficeGradientStop> stops = loaded.Sheets[0].Shapes[0].Fill!.GradientStops;
            // The last color is in the middle, and the first one on both sides of it.
            Assert.Equal((Red, Yellow, Red), (stops[0].Color, stops.Single(stop => stop.Offset == 0.5).Color, stops[stops.Count - 1].Color));
        }

        [Fact]
        public void ReadsAScaledGradientThatIsSwitchedOff() {
            using ExcelDocument document = ExcelDocument.Create();
            document.AddSheet("Data").AddShape("B2:D6", new ExcelShapeOptions { Fill = OfficeShapeFill.LinearGradient(0, new[] { new OfficeGradientStop(0, Red), new OfficeGradientStop(1, Yellow) }) });
            using ExcelDocument loaded = LoadPatched(document, bytes => {
                int type = Find(bytes, new byte[] { 0x80, 0x01, 4, 0, 0, 0 }), flags = Find(bytes, new byte[] { 0xBF, 0x01 }, type);
                bytes[type + 2] = 7;
                bytes[flags + 2] &= 0xEF;
            });
            Assert.Null(loaded.Sheets[0].Shapes[0].Fill);
        }

        [Fact]
        public void ReadsFormattingAfterLineEndsOfTwoCharacters() {
            using ExcelDocument document = ExcelDocument.Create();
            document.AddSheet("Data").AddShape("B2:D6", new ExcelShapeOptions { TextRuns = new[] { new ExcelRichTextRun("A\n\n"), new ExcelRichTextRun("BC") { Bold = true } } });
            using ExcelDocument loaded = LoadPatched(document, new byte[] { (byte)'A', 10, 10, (byte)'B' }, new byte[] { (byte)'A', 13, 10, (byte)'B' });
            Assert.Equal(new[] { ("A\n", false), ("BC", true) }, loaded.Sheets[0].Shapes[0].TextRuns.Select(run => (run.Text, run.Bold)));
        }

        [Fact]
        public void ReadsTheTurnOfAGroupedPictureAndLeavesOutDeletedGroups() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            var options = new ExcelShapeOptions { Width = OfficeLength.Points(40), Height = OfficeLength.Points(20), Fill = OfficeShapeFill.Solid(Red) };
            ExcelGroupShape deleted = sheet.GroupShapes(new ExcelDrawingObject[] {
                sheet.AddShape(OfficeLength.Points(20), OfficeLength.Points(20), options), sheet.AddShape(OfficeLength.Points(100), OfficeLength.Points(20), options)
            }, "Deleted");
            ExcelImage picture = sheet.AddImage(10, 6, OfficePngWriter.Encode(new OfficeRasterImage(20, 10)), new ExcelImageOptions { Name = "Picture", Rotation = 90 });
            sheet.GroupShapes(new ExcelDrawingObject[] { deleted, picture }, "Outer");
            using ExcelDocument loaded = LoadPatched(document, bytes => {
                // The group inside the other one is marked as deleted, but not its shapes.
                int group = Find(bytes, new byte[] { 0x02, 0x00, 0x0A, 0xF0, 8, 0, 0, 0 });
                while ((bytes[group + 12] & 3) != 3) group = Find(bytes, new byte[] { 0x02, 0x00, 0x0A, 0xF0, 8, 0, 0, 0 }, group + 1);
                bytes[group + 12] |= 8;
                // The picture says how it is turned in its group in place of its aspect ratio lock.
                new byte[] { 0xC4, 0x03, 0, 0, 0, 0 }.CopyTo(bytes, Find(bytes, new byte[] { 0x7F, 0x00, 0x80, 0x00, 0x80, 0x00 }));
            });
            ExcelDrawingObject child = Assert.Single(Assert.Single(loaded.Sheets[0].Groups).Children);
            Assert.Equal(("Picture", 0D), (child.Name, Assert.IsType<ExcelImage>(child).Rotation));
        }

        // Loads the workbook as an .xls file with other bytes in it, for content this library reads but doesn't write.
        private static ExcelDocument LoadPatched(ExcelDocument document, Action<byte[]> patch) {
            byte[] bytes = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls });
            patch(bytes);
            return ExcelDocument.Load(new MemoryStream(bytes));
        }

        private static ExcelDocument LoadPatched(ExcelDocument document, byte[] before, byte[] after) =>
            LoadPatched(document, bytes => after.CopyTo(bytes, Find(bytes, before)));

        private static int Find(byte[] bytes, byte[] part, int start = 0) {
            int place = bytes.AsSpan(start).IndexOf(part);
            Assert.True(place >= 0);
            return start + place;
        }

        private static ExcelDocument EditDrawing(ExcelDocument document, Action<XElement> edit) => EditPart(document, "xl/drawings/drawing", edit);

        private static ExcelDocument EditPart(ExcelDocument document, string name, Action<XElement> edit) {
            var package = new MemoryStream();
            byte[] bytes = document.ToBytes();
            package.Write(bytes, 0, bytes.Length);
            using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
                ZipArchiveEntry entry = archive.Entries.Single(item => item.FullName.StartsWith(name, StringComparison.Ordinal) || item.FullName.EndsWith(name, StringComparison.Ordinal));
                using Stream part = entry.Open();
                XElement drawing = XElement.Load(part);
                edit(drawing);
                part.SetLength(0);
                drawing.Save(part);
            }
            package.Position = 0;
            return ExcelDocument.Load(package);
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

        // The name of each linked drawing with its target, the mode of the target and the tooltip.
        private static string[] Links(ExcelDocument document) {
            XNamespace r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
            using var archive = new ZipArchive(new MemoryStream(document.ToBytes()));
            XElement[] links = Drawing(document).Descendants(A + "hlinkClick").ToArray();
            if (links.Length == 0) return Array.Empty<string>();
            using Stream part = archive.Entries.Single(entry => entry.FullName.StartsWith("xl/drawings/_rels/drawing", StringComparison.Ordinal)).Open();
            Dictionary<string, XElement> targets = XElement.Load(part).Elements().ToDictionary(item => (string)item.Attribute("Id")!);
            return links.Select(link => (Names: link.Parent!, Target: targets[(string)link.Attribute(r + "id")!], Tooltip: (string?)link.Attribute("tooltip")))
                .Select(link => $"{(string)link.Names.Attribute("name")!} {(string)link.Target.Attribute("Target")!} {(string?)link.Target.Attribute("TargetMode")} {link.Tooltip}").ToArray();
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
