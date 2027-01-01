using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ExcelShapeFillConnectorGroupTests {
    private static readonly OfficeColor Navy = OfficeColor.FromRgb(0x1F, 0x38, 0x64);
    private static readonly OfficeColor Gold = OfficeColor.FromRgb(0xFF, 0xC0, 0x00);
    private static readonly byte[] Png = Convert.FromBase64String(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNgYAAAAAMAASsJTYQAAAAASUVORK5CYII=");

    [Fact]
    public void AuthoredFillsConnectorsAndGroups_AreValidAndReadBackTyped() {
        using var output = new MemoryStream();
        using (var document = ExcelDocument.Create()) {
            ExcelSheet sheet = document.AddSheet("Flow");
            ExcelShape linear = sheet.AddShape("B2:C4", new ExcelShapeOptions {
                Name = "Linear",
                Fill = OfficeShapeFill.LinearGradient(45, new[] {
                    new OfficeGradientStop(0, Gold), new OfficeGradientStop(0.4, OfficeColor.White), new OfficeGradientStop(1, Navy)
                })
            });
            ExcelShape radial = sheet.AddShape("F2:G4", new ExcelShapeOptions {
                Name = "Radial", ShapeType = OfficePresetShapeType.Ellipse,
                Fill = OfficeShapeFill.PathGradient(OfficeGradientPathShape.Circle, new[] {
                    new OfficeGradientStop(0, OfficeColor.White), new OfficeGradientStop(1, Navy)
                })
            });
            ExcelShape pattern = sheet.AddShape("B8:C10", new ExcelShapeOptions {
                Name = "Pattern", TextBox = true, Text = "Hatched",
                Fill = OfficeShapeFill.Patterned(OfficePresetPatternType.DarkUpwardDiagonal, Navy, OfficeColor.White)
            });
            ExcelShape picture = sheet.AddShape("F8:G10", new ExcelShapeOptions { Name = "Picture", Fill = OfficeShapeFill.Picture(Png) });
            sheet.AddConnector(linear, radial, new ExcelConnectorOptions {
                Name = "Link", Kind = OfficeConnectorKind.Elbow, StrokeColor = Navy, StrokeWidth = OfficeLength.Points(1.5),
                StrokeDashStyle = OfficeStrokeDashStyle.Dash, StartArrow = OfficeLineMarkerKind.Oval, EndArrow = OfficeLineMarkerKind.Triangle
            });
            ExcelConnector down = sheet.AddConnector(linear, pattern, new ExcelConnectorOptions { Name = "Down", Kind = OfficeConnectorKind.Curved });
            sheet.AddConnector(OfficeLength.Points(20), OfficeLength.Points(250), OfficeLength.Points(200), OfficeLength.Points(220),
                new ExcelConnectorOptions { Name = "Free" });
            sheet.GroupShapes(new ExcelDrawingObject[] { pattern, picture, down }, "Lower");
            document.Save(output);
        }

        output.Position = 0;
        using (var package = SpreadsheetDocument.Open(output, false)) {
            Assert.Empty(new OpenXmlValidator().Validate(package));
        }

        output.Position = 0;
        using var reopened = ExcelDocument.Load(output);
        ExcelSheet saved = reopened.Sheets[0];
        Assert.Equal(new[] { "Linear", "Radial" }, saved.Shapes.Select(shape => shape.Name));

        OfficeShapeFill linearFill = saved.GetShape("Linear")!.Fill!;
        Assert.Equal((OfficeShapeFillKind.LinearGradient, 45D), (linearFill.Kind, linearFill.GradientAngleDegrees));
        Assert.Equal(new[] { (0D, Gold), (0.4D, OfficeColor.White), (1D, Navy) }, linearFill.GradientStops.Select(stop => (stop.Offset, stop.Color)));
        OfficeShapeFill radialFill = saved.GetShape("Radial")!.Fill!;
        Assert.Equal((OfficeShapeFillKind.PathGradient, OfficeGradientPathShape.Circle), (radialFill.Kind, radialFill.GradientPath));

        ExcelConnector link = saved.GetConnector("Link")!;
        Assert.Equal((OfficeConnectorKind.Elbow, Navy, OfficeLength.Points(1.5), OfficeStrokeDashStyle.Dash),
            (link.Kind, link.StrokeColor!.Value, link.StrokeWidth, link.StrokeDashStyle));
        Assert.Equal((OfficeLineMarkerKind.Oval, OfficeLineMarkerKind.Triangle), (link.StartArrow, link.EndArrow));
        // The right side of the rectangle faces the left side of the ellipse.
        Assert.Equal(("Linear", 3, "Radial", 2), (link.StartShape!.Name, link.StartSite!.Value, link.EndShape!.Name, link.EndSite!.Value));
        ExcelConnector free = saved.GetConnector("Free")!;
        Assert.Equal((OfficeConnectorKind.Straight, (ExcelDrawingObject?)null), (free.Kind, free.StartShape));
        Assert.Equal((OfficeLength.Points(180), OfficeLength.Points(30)), (free.Width, free.Height));

        ExcelGroupShape lower = Assert.Single(saved.Groups);
        Assert.Equal("Lower", lower.Name);
        Assert.Equal(new[] { "Pattern", "Picture", "Down" }, lower.Children.Select(child => child.Name));
        ExcelShape groupedPattern = Assert.IsType<ExcelShape>(lower.Children[0]);
        OfficeShapeFill patternFill = groupedPattern.Fill!;
        Assert.Equal((OfficeShapeFillKind.Pattern, OfficePresetPatternType.DarkUpwardDiagonal, Navy, OfficeColor.White),
            (patternFill.Kind, patternFill.Pattern, patternFill.Color, patternFill.BackgroundColor));
        Assert.Equal("Hatched", groupedPattern.Text);
        OfficeShapeFill pictureFill = Assert.IsType<ExcelShape>(lower.Children[1]).Fill!;
        Assert.Equal((OfficeShapeFillKind.Picture, "image/png"), (pictureFill.Kind, pictureFill.ImageContentType));
        Assert.Equal(Png, pictureFill.ImageBytes);
        ExcelConnector groupedDown = Assert.IsType<ExcelConnector>(lower.Children[2]);
        Assert.Equal((OfficeConnectorKind.Curved, "Linear", "Pattern"), (groupedDown.Kind, groupedDown.StartShape!.Name, groupedDown.EndShape!.Name));
        Assert.Equal("Lower", groupedDown.ParentGroup!.Name);
    }

    [Fact]
    public void ExcelForMacFillsConnectorsAndGroup_ReadThroughTheTypedModel() {
        string fixture = Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents",
            "ExcelPreservationCorpus", "excel-mac-shape-fills-connectors.xlsx");
        using var document = ExcelDocument.Load(fixture, new ExcelLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly });
        ExcelSheet sheet = document.Sheets[0];
        Assert.Equal(new[] { "Gradient", "Radial", "Pattern", "PictureFill" }, sheet.Shapes.Select(shape => shape.Name));

        OfficeShapeFill gradient = sheet.GetShape("Gradient")!.Fill!;
        Assert.Equal((OfficeShapeFillKind.LinearGradient, 90D, 3), (gradient.Kind, gradient.GradientAngleDegrees, gradient.GradientStops.Count));
        Assert.Equal(new[] { 0D, 0.5D, 1D }, gradient.GradientStops.Select(stop => stop.Offset));
        OfficeShapeFill radial = sheet.GetShape("Radial")!.Fill!;
        Assert.Equal((OfficeShapeFillKind.PathGradient, OfficeGradientPathShape.Rectangle), (radial.Kind, radial.GradientPath));
        OfficeShapeFill pattern = sheet.GetShape("Pattern")!.Fill!;
        Assert.Equal((OfficeShapeFillKind.Pattern, OfficePresetPatternType.DarkUpwardDiagonal), (pattern.Kind, pattern.Pattern));
        OfficeShapeFill picture = sheet.GetShape("PictureFill")!.Fill!;
        Assert.Equal(OfficeShapeFillKind.Picture, picture.Kind);
        Assert.NotEmpty(picture.ImageBytes!);

        ExcelConnector curve = Assert.Single(sheet.Connectors);
        Assert.Equal(("Curve", OfficeConnectorKind.Curved), (curve.Name, curve.Kind));

        ExcelGroupShape flow = Assert.Single(sheet.Groups);
        Assert.Equal(new[] { "From", "To", "Elbow", "Straight" }, flow.Children.Select(child => child.Name));
        ExcelConnector elbow = Assert.IsType<ExcelConnector>(flow.Children[2]);
        Assert.Equal(OfficeConnectorKind.Elbow, elbow.Kind);
        Assert.Equal(("From", "To"), (elbow.StartShape!.Name, elbow.EndShape!.Name));
        Assert.Equal((3, 1), (elbow.StartSite!.Value, elbow.EndSite!.Value));
        Assert.Equal((OfficeColor.FromRgb(0xC0, 0, 0), OfficeLength.Points(2), OfficeLineMarkerKind.None, OfficeLineMarkerKind.Triangle),
            (elbow.StrokeColor!.Value, elbow.StrokeWidth, elbow.StartArrow, elbow.EndArrow));
        ExcelConnector straight = Assert.IsType<ExcelConnector>(flow.Children[3]);
        Assert.Equal((OfficeConnectorKind.Straight, OfficeStrokeDashStyle.Dash, OfficeLineMarkerKind.Oval), (straight.Kind, straight.StrokeDashStyle, straight.StartArrow));
    }

    [Fact]
    public void Groups_MoveResizeUngroupAndRemoveTogetherWithTheirDrawings() {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Groups");
        ExcelShape left = sheet.AddShape("B2:C3", new ExcelShapeOptions { Name = "Left", Fill = Gold });
        ExcelShape right = sheet.AddShape("E2:F3", new ExcelShapeOptions { Name = "Right", Fill = Navy });
        ExcelConnector link = sheet.AddConnector(left, right, new ExcelConnectorOptions { Name = "Link" });
        long rightWidth = right.Width.ToEmus();
        ExcelGroupShape pair = sheet.GroupShapes(new ExcelDrawingObject[] { left, right, link }, "Pair");
        Assert.Throws<InvalidOperationException>(() => left.MoveTo(5, 5));
        Assert.Throws<ArgumentException>(() => sheet.GroupShapes(new ExcelDrawingObject[] { left, pair }));

        pair.MoveTo(10, 3);
        pair.Size(OfficeLength.Emus(pair.Width.ToEmus() * 2), pair.Height);
        using var reopened = ExcelDocument.Load(new MemoryStream(document.ToBytes()));
        ExcelSheet saved = reopened.Sheets[0];
        IReadOnlyList<ExcelDrawingObject> released = Assert.Single(saved.Groups).Ungroup();

        Assert.Equal(new[] { "Left", "Right", "Link" }, released.Select(drawing => drawing.Name));
        Assert.Empty(saved.Groups);
        ExcelShape savedLeft = saved.GetShape("Left")!;
        Assert.Equal((10, 3, 0L), (savedLeft.RowIndex, savedLeft.ColumnIndex, savedLeft.OffsetX.ToEmus()));
        Assert.InRange(saved.GetShape("Right")!.Width.ToEmus() - rightWidth * 2, -2, 2);
        Assert.Equal(("Left", "Right"), (saved.GetConnector("Link")!.StartShape!.Name, saved.GetConnector("Link")!.EndShape!.Name));

        ExcelConnector savedLink = saved.GetConnector("Link")!;
        savedLink.MoveTo(20, 1);
        Assert.Equal((20, 1, (ExcelDrawingObject?)null), (savedLink.RowIndex, savedLink.ColumnIndex, savedLink.StartShape));

        saved.GroupShapes(saved.Shapes.Cast<ExcelDrawingObject>(), "Again").Remove();
        Assert.Empty(saved.Shapes);
        savedLink.Remove();
        using var package = SpreadsheetDocument.Open(new MemoryStream(reopened.ToBytes()), false);
        Assert.Null(package.WorkbookPart!.WorksheetParts.Single().DrawingsPart);
    }

    [Fact]
    public void Ungroup_RefusesAGroupHoldingAChartAndKeepsItWhole() {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Groups");
        ExcelShape left = sheet.AddShape("B2:C3", new ExcelShapeOptions { Name = "Left" });
        ExcelShape right = sheet.AddShape("E2:F3", new ExcelShapeOptions { Name = "Right" });
        sheet.GroupShapes(new ExcelDrawingObject[] { left, right }, "Pair");
        var output = new MemoryStream();
        document.Save(output);

        // Excel can group a chart with shapes; its graphic frame sits in the group beside them.
        using (SpreadsheetDocument package = SpreadsheetDocument.Open(output, true)) {
            DrawingsPart drawings = package.WorkbookPart!.WorksheetParts.Single().DrawingsPart!;
            var group = drawings.WorksheetDrawing.Descendants<DocumentFormat.OpenXml.Drawing.Spreadsheet.GroupShape>().Single();
            group.AppendChild(new DocumentFormat.OpenXml.Drawing.Spreadsheet.GraphicFrame());
            drawings.WorksheetDrawing.Save();
        }

        output.Position = 0;
        using var reopened = ExcelDocument.Load(output);
        ExcelSheet saved = reopened.Sheets[0];
        Assert.Throws<InvalidOperationException>(() => Assert.Single(saved.Groups).Ungroup());
        Assert.Equal(new[] { "Left", "Right" }, Assert.Single(saved.Groups).Children.Select(child => child.Name));
    }

    [Fact]
    public void GradientStopsSurviveAStrictSave() {
        using var output = new MemoryStream();
        using (var document = ExcelDocument.Create()) {
            document.AddSheet("Flow").AddShape("B2:C4", new ExcelShapeOptions {
                Name = "Linear",
                Fill = OfficeShapeFill.LinearGradient(45, new[] {
                    new OfficeGradientStop(0, Gold), new OfficeGradientStop(0.4, OfficeColor.White), new OfficeGradientStop(1, Navy)
                })
            });
            document.Save(output, new ExcelSaveOptions { StrictOpenXml = true });
        }

        output.Position = 0;
        using var reopened = ExcelDocument.Load(output);
        Assert.Equal(new[] { 0D, 0.4D, 1D }, reopened.Sheets[0].GetShape("Linear")!.Fill!.GradientStops.Select(stop => stop.Offset));
    }

    [Theory]
    [InlineData("rot")]
    [InlineData("flipH")]
    public void Ungroup_RefusesARotatedOrFlippedGroupAndKeepsItWhole(string transform) {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Groups");
        ExcelShape left = sheet.AddShape("B8:C9", new ExcelShapeOptions { Name = "Left" });
        ExcelShape right = sheet.AddShape("E8:F9", new ExcelShapeOptions { Name = "Right" });
        sheet.GroupShapes(new ExcelDrawingObject[] { left, right }, "Pair");
        var bytes = PackageEntries.RewriteXml(document.ToBytes(), "xl/drawings/drawing1.xml", root => {
            var frame = root.Descendants().Single(element => element.Name.LocalName == "grpSpPr").Elements().Single();
            frame.SetAttributeValue(transform, transform == "rot" ? "5400000" : "1");
        });
        using var output = new MemoryStream(bytes);
        using var reopened = ExcelDocument.Load(output);
        ExcelSheet saved = reopened.Sheets[0];
        var drawingsOnSheet = saved.Range("A1:H16").CreateVisualSnapshot().DrawingObjects;
        Assert.Equal(2, drawingsOnSheet.Count);
        if (transform == "rot") {
            Assert.True(drawingsOnSheet[0].Y < drawingsOnSheet[1].Y);
            // The broad anchor describes the rotated outline. The unturned frames must be tall.
            Assert.All(drawingsOnSheet, item => {
                Assert.Equal(90D, item.RotationDegrees);
                Assert.True(item.Height > item.Width);
            });
        } else {
            Assert.True(drawingsOnSheet[0].X > drawingsOnSheet[1].X);
            Assert.All(drawingsOnSheet, item => Assert.True(item.HorizontalFlip));
        }
        Assert.Throws<InvalidOperationException>(() => Assert.Single(saved.Groups).Ungroup());
        Assert.Equal(new[] { "Left", "Right" }, Assert.Single(saved.Groups).Children.Select(child => child.Name));
    }

    [Fact]
    public void WorksheetExports_DrawGroupedPicturesAndShapePaint() {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Visual");
        ExcelShape first = sheet.AddShape("B2:C4", new ExcelShapeOptions { Name = "First", Fill = OfficeShapeFill.LinearGradient(90, Gold, Navy) });
        ExcelShape second = sheet.AddShape("F2:G4", new ExcelShapeOptions { Name = "Second", Fill = Gold });
        ExcelConnector link = sheet.AddConnector(first, second, new ExcelConnectorOptions {
            Name = "Link", Kind = OfficeConnectorKind.Elbow, StrokeColor = Navy, EndArrow = OfficeLineMarkerKind.Triangle
        });
        sheet.GroupShapes(new ExcelDrawingObject[] { first, second, link }, "Flow");
        sheet.AddShape("B8:C10", new ExcelShapeOptions {
            Name = "Hatched", Fill = OfficeShapeFill.Patterned(OfficePresetPatternType.Cross, Navy, OfficeColor.White)
        });

        ExcelShape photo = sheet.AddShape("D8:E10", new ExcelShapeOptions { Name = "Photo", Fill = OfficeShapeFill.Picture(Png) });
        ExcelImage image = sheet.AddImage("F8:G10", Png, new ExcelImageOptions { Name = "Image" });
        sheet.GroupShapes(new ExcelDrawingObject[] { photo, image }, "Photos");
        sheet.Cell(1, 1).Value("Paint");
        sheet.Cell(12, 8).Value("End");
        ExcelRange range = sheet.Range("A1:H12");
        ExcelRangeVisualInfo snapshot = range.CreateVisualSnapshot();
        Assert.Equal(new[] { "First", "Second", "Link", "Hatched", "Photo", "Image" }, snapshot.DrawingObjects.Select(drawing => drawing.Name));
        ExcelVisualDrawingObject gradient = snapshot.DrawingObjects[0];
        Assert.Equal(OfficeShapeFillKind.LinearGradient, gradient.Fill!.Kind);
        ExcelVisualDrawingObject connector = snapshot.DrawingObjects[2];
        Assert.Equal(("bentConnector3", OfficeLineMarkerKind.Triangle), (connector.ShapePresetName, connector.EndArrow));
        // Grouped drawings keep their own places: the second shape starts at column F.
        Assert.True(snapshot.DrawingObjects[1].X > gradient.X + gradient.Width);
        Assert.DoesNotContain(snapshot.Diagnostics, diagnostic => diagnostic.Code == ExcelImageExportDiagnosticCodes.DrawingShapeUnsupported);
        Assert.Equal(OfficePresetPatternType.Cross, snapshot.DrawingObjects[3].Fill!.Pattern);
        Assert.All(snapshot.DrawingObjects.Skip(4), picture => Assert.Equal(Png, picture.Fill!.ImageBytes));

        var imagesOnly = range.CreateVisualSnapshot(new ExcelImageExportOptions { Content = ExcelImageExportContent.Images });
        Assert.Equal("Image", Assert.Single(imagesOnly.DrawingObjects).Name);
        var shapesOnly = range.CreateVisualSnapshot(new ExcelImageExportOptions { Content = ExcelImageExportContent.DrawingObjects });
        Assert.Contains(shapesOnly.DrawingObjects, item => item.Name == "Photo");
        Assert.DoesNotContain(shapesOnly.DrawingObjects, item => item.Name == "Image");

        var limited = range.CreateVisualSnapshot(new ExcelImageExportOptions { MaxTotalSourceImageBytes = Png.LongLength });
        Assert.Single(limited.DrawingObjects.Where(item => item.Fill?.Kind == OfficeShapeFillKind.Picture));
        Assert.Contains(limited.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.ImageBytesMissing);

        OfficeImageExportResult png = range.ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Png, Gridlines = null });
        Assert.DoesNotContain(png.Diagnostics, diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Error);
        var result = document.ConvertToPdfWithEvidence(new ExcelPdfExportOptions {
            WorksheetLayout = ExcelPdfWorksheetLayoutMode.WorksheetCanvas
        });
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(result.ToBytes());
        // The hatch must survive the PDF projection alongside the two one-pixel pictures.
        var images = pdf.GetPage(1).GetImages().ToList();
        Assert.Contains(images, item => item.WidthInSamples > 1 && item.HeightInSamples > 1);
        Assert.Equal(2, images.Count(item => item.WidthInSamples == 1));
    }

    [Fact]
    public void AbsoluteDrawingKeepsTheOffsetAtTheRowLookupLimit() {
        using var document = ExcelDocument.Create();
        var sheet = document.AddSheet("Boundary");
        sheet.DefaultRowHeight(OfficeLength.Pixels(10));
        sheet.AddShape(OfficeLength.Zero, OfficeLength.Pixels(10));
        sheet.AddShape(OfficeLength.Zero, OfficeLength.Pixels(100000));
        var drawings = OfficeIMO.Excel.Utilities.ExcelWorksheetDrawingObjectResolver.FindDrawingObjects(sheet);
        Assert.Equal((2, 0), (drawings[0].Row, drawings[0].OffsetYPixels));
        Assert.Equal((10000, 10), (drawings[1].Row, drawings[1].OffsetYPixels));
        var visible = sheet.Range("A1:F12").CreateVisualSnapshot();
        Assert.Equal(10D, Assert.Single(visible.DrawingObjects).Y);

        // A picture at the same physical height belongs to row 2, inside the print area.
        sheet.AddImage(OfficeLength.Pixels(100), OfficeLength.Pixels(10), Png, new ExcelImageOptions {
            Width = OfficeLength.Pixels(24), Height = OfficeLength.Pixels(16)
        });
        sheet.Cell(2, 2).Value("Start");
        sheet.Cell(8, 5).Value("End");
        sheet.PageSetup.PrintArea = "B2:E8";
        var result = document.ConvertToPdfWithEvidence(new ExcelPdfExportOptions {
            WorksheetLayout = ExcelPdfWorksheetLayoutMode.WorksheetCanvas, HeaderRowCount = 0
        });
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(result.ToBytes());
        Assert.Single(pdf.GetPage(1).GetImages());
    }

    [Fact]
    public void AStretchedGroupScalesItsPicturesAfterTheirLocalRotation() {
        using var document = ExcelDocument.Create();
        var sheet = document.AddSheet("Pictures");
        var pictures = new[] { "B2", "F2" }.Select(cell => sheet.AddImage(cell, Png, new ExcelImageOptions {
            Name = cell, Width = OfficeLength.Pixels(100), Height = OfficeLength.Pixels(100)
        })).ToArray();
        var group = sheet.GroupShapes(pictures, "Stretched");
        group.Size(OfficeLength.Emus(group.Width.ToEmus() * 2), group.Height);
        var bytes = PackageEntries.RewriteXml(document.ToBytes(), "xl/drawings/drawing1.xml", root => {
            XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
            var frames = root.Descendants(root.Name.Namespace + "pic").Descendants(a + "xfrm").ToArray();
            frames[0].SetAttributeValue("rot", 90 * 60000);
            frames[1].SetAttributeValue("rot", 45 * 60000);
        });
        using var reopened = ExcelDocument.Load(new MemoryStream(bytes));
        var snapshot = reopened.Sheets[0].Range("A1:Q16").CreateVisualSnapshot();
        var picture = Assert.Single(snapshot.DrawingObjects);
        Assert.Equal(90D, picture.RotationDegrees);
        Assert.Equal(100D, picture.Width);
        Assert.Equal(200D, picture.Height);
        Assert.Contains(snapshot.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.DrawingShapeUnsupported);
    }

    [Fact]
    public void NestedRotationsCancelBeforeGroupScaling() {
        using var document = ExcelDocument.Create();
        var sheet = document.AddSheet("Visual");
        var picture = sheet.AddImage("B2", Png, new ExcelImageOptions {
            Name = "Photo", Width = OfficeLength.Pixels(60), Height = OfficeLength.Pixels(40)
        });
        var inner = sheet.GroupShapes(new ExcelDrawingObject[] { picture, sheet.AddShape("B5:C6") });
        var outer = sheet.GroupShapes(new ExcelDrawingObject[] { inner, sheet.AddShape("D2:E3") });
        outer.Size(OfficeLength.Emus(outer.Width.ToEmus() * 2), outer.Height);
        var bytes = PackageEntries.RewriteXml(document.ToBytes(), "xl/drawings/drawing1.xml", root => {
            XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
            root.Descendants(root.Name.Namespace + "grpSpPr").Last().Element(a + "xfrm")!.SetAttributeValue("rot", 45 * 60000);
            root.Descendants(root.Name.Namespace + "pic").Descendants(a + "xfrm").Single().SetAttributeValue("rot", -45 * 60000);
        });
        using var reopened = ExcelDocument.Load(new MemoryStream(bytes));
        var snapshot = reopened.Sheets[0].Range("A1:Q16").CreateVisualSnapshot();
        var photo = Assert.Single(snapshot.DrawingObjects.Where(d => d.Name == "Photo"));
        Assert.Equal(0D, photo.RotationDegrees, 6);
        Assert.Equal((120D, 40D), (photo.Width, photo.Height));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void RotatedPictureFillSpillsBackAcrossAManualBreak(bool columns) {
        using var document = ExcelDocument.Create();
        var sheet = document.AddSheet("Split");
        sheet.Cell(1, 1).Value("Start");
        sheet.Cell(12, 6).Value("End");
        sheet.PageSetup.PrintArea = "A1:F12";
        if (columns) sheet.AddManualColumnPageBreak(2);
        else sheet.AddManualRowPageBreak(6);
        sheet.AddShape(columns ? "C2" : "B7", new ExcelShapeOptions {
            Width = OfficeLength.Pixels(columns ? 20 : 100),
            Height = OfficeLength.Pixels(columns ? 100 : 20),
            Fill = OfficeShapeFill.Picture(Png), Rotation = 30
        });
        var result = document.ConvertToPdfWithEvidence(new ExcelPdfExportOptions {
            WorksheetLayout = ExcelPdfWorksheetLayoutMode.WorksheetCanvas, IncludeSheetHeadings = false, HeaderRowCount = 0
        });
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(result.ToBytes());
        Assert.Equal(2, pdf.NumberOfPages);
        Assert.All(pdf.GetPages(), page => Assert.Single(page.GetImages()));
    }

    [Theory]
    [InlineData(44, false)]
    [InlineData(45, true)]
    [InlineData(90, true)]
    [InlineData(135, false)]
    [InlineData(270, true)]
    [InlineData(-90, true)]
    public void RotatedDrawingsKeepTheirSizeInsideAnAnchorAroundTheirOutline(double rotation, bool turned) {
        OfficeLength width = OfficeLength.Pixels(120), height = OfficeLength.Pixels(80);
        using var document = ExcelDocument.Create();
        var sheet = document.AddSheet("Turned");
        sheet.AddImage("B2", Png, new ExcelImageOptions { Name = "Image", Width = width, Height = height, Rotation = rotation });
        sheet.AddShape("E2", new ExcelShapeOptions { Name = "Shape", Width = width, Height = height, Rotation = rotation });
        sheet.AddImage("B12", Png, new ExcelImageOptions { Name = "Later image", Width = width, Height = height }).Rotation = rotation;
        var later = sheet.AddShape("E12", new ExcelShapeOptions { Name = "Later shape", Width = OfficeLength.Pixels(10), Height = OfficeLength.Pixels(10) });
        later.Rotation = rotation;
        later.Size(width, height);
        sheet.AddImage(OfficeLength.Pixels(500), OfficeLength.Pixels(300), Png,
            new ExcelImageOptions { Name = "Free image", Width = width, Height = height, Rotation = rotation });
        sheet.AddShape(OfficeLength.Pixels(700), OfficeLength.Pixels(300),
            new ExcelShapeOptions { Name = "Free shape", Width = width, Height = height, Rotation = rotation });

        byte[] bytes = document.ToBytes();
        (long, long) frame = (width.ToEmus(), height.ToEmus()), outline = turned ? (height.ToEmus(), width.ToEmus()) : frame;
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        XElement root = PackageEntries.ReadXml(bytes, "xl/drawings/drawing1.xml").Root!;
        XNamespace xdr = root.Name.Namespace;
        static (long, long) Size(XElement extent) => ((long)extent.Attribute("cx")!, (long)extent.Attribute("cy")!);
        Assert.Equal(6, root.Elements().Count());
        Assert.All(root.Elements(), anchor => {
            Assert.Equal(outline, Size(anchor.Element(xdr + "ext")!));
            Assert.Equal(frame, Size(anchor.Descendants(a + "xfrm").Single().Element(a + "ext")!));
        });

        using var reopened = ExcelDocument.Load(new MemoryStream(bytes));
        var loaded = reopened.Sheets[0];
        Assert.All(loaded.Images, image => Assert.Equal((width, height), (image.Width, image.Height)));
        Assert.All(loaded.Shapes, shape => Assert.Equal((width, height), (shape.Width, shape.Height)));
        Assert.True(loaded.Images.Single(image => image.Name == "Free image").TryGetAbsoluteAnchorBounds(out var x, out var y, out var w, out var h));
        Assert.Equal((OfficeLength.Pixels(500), OfficeLength.Pixels(300), width, height), (x, y, w, h));

        // The picture turns about the centre of its anchor, which is where Excel draws it.
        var snapshot = loaded.Range("A1:Z40").CreateVisualSnapshot();
        var drawn = snapshot.Images.Single(image => image.Name == "Image");
        Assert.Equal((120D, 80D), (drawn.Width, drawn.Height));
        Assert.Equal(turned ? -20D : 0D, drawn.X - snapshot.Columns.Single(column => column.Index == 2).X, 3);
        Assert.Equal(turned ? 20D : 0D, drawn.Y - snapshot.Rows.Single(row => row.Index == 2).Y, 3);

        foreach (var image in loaded.Images) image.Rotation = 0;
        foreach (var shape in loaded.Shapes) shape.Rotation = 0;
        root = PackageEntries.ReadXml(reopened.ToBytes(), "xl/drawings/drawing1.xml").Root!;
        Assert.All(root.Elements(), anchor => Assert.Equal(frame, Size(anchor.Element(xdr + "ext")!)));
    }

    [Fact]
    public void RangeHoldsAQuarterTurnedDrawingAsItIsSeen() {
        using var document = ExcelDocument.Create();
        var sheet = document.AddSheet("Turned");
        var straight = sheet.AddShape("B2:C9", new ExcelShapeOptions { Name = "Straight" });
        var shape = sheet.AddShape("E2:F9", new ExcelShapeOptions { Name = "Shape", Rotation = 90 });
        var image = sheet.AddImage("H2:I9", Png, new ExcelImageOptions { Name = "Image", Rotation = 270 });
        Assert.Equal((straight.Height, straight.Width), (shape.Width, shape.Height));
        Assert.Equal((straight.Height, straight.Width), (image.Width, image.Height));
    }

    [Fact]
    public void RotatedChildReachesIntoAnAdjacentRange() {
        using var document = ExcelDocument.Create();
        var sheet = document.AddSheet("Visual");
        var tall = sheet.AddShape("B2", new ExcelShapeOptions {
            Name = "Tall", Width = OfficeLength.Pixels(20), Height = OfficeLength.Pixels(240), Fill = Gold
        });
        var label = sheet.AddShape("G2", new ExcelShapeOptions { Name = "Label", Fill = Navy });
        sheet.GroupShapes(new ExcelDrawingObject[] { tall, label }, "Flow");
        var bytes = PackageEntries.RewriteXml(document.ToBytes(), "xl/drawings/drawing1.xml", root => {
            XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
            root.Descendants(root.Name.Namespace + "sp").First().Descendants(a + "xfrm").Single()
                .SetAttributeValue("rot", 90 * 60000);
        });
        using var loaded = ExcelDocument.Load(new MemoryStream(bytes));
        var drawing = Assert.Single(loaded.Sheets[0].Range("C1:D16").CreateVisualSnapshot().DrawingObjects);
        Assert.Equal("Tall", drawing.Name);
        Assert.True(drawing.X + drawing.Width < 0);
    }

    [Fact]
    public void WidePictureTilesAreFilteredAndPaintedAboveTheShadow() {
        var tile = new OfficeRasterImage(2, 1, OfficeColor.Black);
        tile.SetPixel(1, 0, OfficeColor.White);
        using var document = ExcelDocument.Create();
        var sheet = document.AddSheet("Visual");
        sheet.AddShape("A1", new ExcelShapeOptions {
            Width = OfficeLength.Pixels(4096), Height = OfficeLength.Pixels(20),
            Fill = OfficeShapeFill.Picture(tile.ToBytes(OfficeImageExportFormat.Png), tile: true)
        });
        var bytes = PackageEntries.RewriteXml(document.ToBytes(), "xl/drawings/drawing1.xml", root => {
            XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
            var shape = root.Descendants(root.Name.Namespace + "spPr").Single();
            shape.Add(new XElement(a + "effectLst", new XElement(a + "outerShdw", new XAttribute("dist", 9525),
                new XElement(a + "srgbClr", new XAttribute("val", "000000")))));
        });
        using var loaded = ExcelDocument.Load(new MemoryStream(bytes));
        var snapshot = loaded.Sheets[0].Range("A1:C3").CreateVisualSnapshot();
        var scene = ExcelRangeImageRenderer.CreateOfficeDrawing(Assert.Single(snapshot.DrawingObjects), 1).Drawing;
        Assert.NotNull(Assert.IsType<OfficeDrawingShape>(scene.Elements[0]).Shape.Shadow);
        var fill = Assert.IsType<OfficeDrawingGroup>(scene.Elements[1]);
        var image = Assert.Single(fill.Drawing.Images);
        Assert.True(OfficeRasterImageDecoder.TryDecode(image.Bytes, out var filtered));
        Assert.InRange((int)filtered!.GetPixelRow(0)[0], 127, 128);
        Assert.Null(Assert.IsType<OfficeDrawingShape>(scene.Elements[2]).Shape.Shadow);
    }

    [Theory]
    [InlineData("alpha")]
    [InlineData("tile")]
    [InlineData("srcRect")]
    [InlineData("fillRect")]
    [InlineData("inherited")]
    [InlineData("custGeom")]
    [InlineData("hiddenPicture")]
    [InlineData("hiddenGroup")]
    public void GroupedPicturesDoNotExposeHiddenPixels(string restriction) {
        using var document = ExcelDocument.Create();
        var sheet = document.AddSheet("Visual");
        var photo = sheet.AddImage("B2:C4", Png, new ExcelImageOptions { Name = "Private" });
        var label = sheet.AddShape("E2:F4", new ExcelShapeOptions { Name = "Label" });
        sheet.GroupShapes(new ExcelDrawingObject[] { photo, label }, "Group");
        var bytes = PackageEntries.RewriteXml(document.ToBytes(), "xl/drawings/drawing1.xml", root => {
            var fill = root.Descendants().Single(item => item.Name.LocalName == "blipFill");
            XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
            fill.Element(a + "srcRect")?.Remove();
            var xdr = root.Name.Namespace;
            var group = root.Descendants(xdr + "grpSp").Single();
            var pic = group.Element(xdr + "pic")!;
            if (restriction == "alpha") {
                fill.Element(a + "blip")!.AddFirst(new XElement(a + "alphaRepl", new XAttribute("a", "0")));
            } else if (restriction == "tile") {
                fill.Element(a + "stretch")!.ReplaceWith(new XElement(a + "tile", new XAttribute("sx", "50000"), new XAttribute("flip", "xy")));
            } else if (restriction == "hiddenGroup" || restriction == "hiddenPicture") {
                var properties = restriction == "hiddenGroup" ? group.Element(xdr + "nvGrpSpPr") : pic.Element(xdr + "nvPicPr");
                properties!.Element(xdr + "cNvPr")!.SetAttributeValue("hidden", "1");
            } else if (restriction == "custGeom") {
                var properties = pic.Element(xdr + "spPr")!;
                properties.Element(a + "prstGeom")?.Remove();
                properties.Add(new XElement(a + "custGeom", new XElement(a + "pathLst")));
            } else if (restriction == "fillRect") {
                fill.Element(a + "stretch")!.ReplaceNodes(new XElement(a + "fillRect", new XAttribute("r", "-50000")));
            } else {
                fill.Element(a + "blip")!.AddAfterSelf(new XElement(a + "srcRect", new XAttribute("l", "50000")));
                if (restriction == "inherited") {
                    fill.Name = a + "blipFill";
                    group.Element(xdr + "grpSpPr")!.Add(fill);
                    pic.Remove();
                    var properties = group.Element(xdr + "sp")!.Element(xdr + "spPr")!;
                    properties.Elements().Where(e => e.Name.LocalName.EndsWith("Fill", StringComparison.Ordinal)).Remove();
                    properties.Add(new XElement(a + "grpFill"));
                }
            }
        });
        using var reopened = ExcelDocument.Load(new MemoryStream(bytes));
        var snapshot = reopened.Sheets[0].Range("A1:H12").CreateVisualSnapshot();
        Assert.DoesNotContain(snapshot.DrawingObjects, item => item.Fill?.ImageBytes != null);
        if (restriction == "hiddenGroup") Assert.Empty(snapshot.DrawingObjects);
        else if (restriction != "hiddenPicture") Assert.Contains(snapshot.Diagnostics,
            item => item.Code == ExcelImageExportDiagnosticCodes.DrawingShapeUnsupported);
    }

    [Fact]
    public void QuarterTurnedShapeCoversItsCellOutlineWhenExportRowsDifferFromTheSheet() {
        (int Left, int Top, int Right, int Bottom) Painted(double width, double height, double rotation) {
            using var document = ExcelDocument.Create();
            var sheet = document.AddSheet("Turned");
            sheet.Cell(1, 1).Value("Start");
            sheet.AddShape("B2", new ExcelShapeOptions {
                Width = OfficeLength.Pixels(width), Height = OfficeLength.Pixels(height), Rotation = rotation,
                Fill = OfficeShapeFill.Solid(OfficeColor.Blue)
            });
            var image = sheet.Range("A1:F12").ToImage(new ExcelImageExportOptions {
                Format = OfficeImageExportFormat.Png, Gridlines = null, DefaultRowHeight = OfficeLength.Pixels(40)
            });
            Assert.True(OfficeRasterImageDecoder.TryDecode(image.Bytes, out var raster));
            int left = int.MaxValue, top = int.MaxValue, right = -1, bottom = -1;
            for (int y = 0; y < raster!.Height; y++)
                for (int x = 0; x < raster.Width; x++) {
                    var pixel = raster.GetPixel(x, y);
                    if (pixel.B < 200 || pixel.R > 100) continue;
                    left = Math.Min(left, x); top = Math.Min(top, y); right = Math.Max(right, x); bottom = Math.Max(bottom, y);
                }
            Assert.True(right >= left && bottom >= top, "The shape was not drawn.");
            return (left, top, right, bottom);
        }
        // A 120 by 80 shape turned upright covers the same area as an upright 80 by 120 shape in the same cell.
        var upright = Painted(80, 120, 0);
        var turned = Painted(120, 80, 90);
        Assert.InRange(Math.Abs(turned.Top - upright.Top), 0, 2);
        Assert.InRange(Math.Abs(turned.Left - upright.Left), 0, 2);
        Assert.InRange(Math.Abs(turned.Bottom - upright.Bottom), 0, 2);
        Assert.InRange(Math.Abs(turned.Right - upright.Right), 0, 2);
    }

    [Fact]
    public void QuarterTurnedShapeInHiddenRowsIsLeftOutOfImageAndPdfExport() {
        (byte[] Png, OfficeImageExportResult Image, int PdfImages) Export(bool withShape) {
            using var document = ExcelDocument.Create();
            var sheet = document.AddSheet("Hidden");
            sheet.Cell(1, 1).Value("Start");
            sheet.Cell(14, 6).Value("End");
            // The turned frame of a 120 by 80 shape at B5 starts on row 6, but Excel anchors it to row 5. Its outline ends in row 11.
            if (withShape) {
                sheet.AddShape("B5", new ExcelShapeOptions {
                    Width = OfficeLength.Pixels(120), Height = OfficeLength.Pixels(80), Rotation = 90, Fill = OfficeShapeFill.Picture(Png)
                });
            }
            for (int row = 5; row <= 11; row++) sheet.SetRowHidden(row, true);
            var image = sheet.Range("A1:F14").ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Png, Gridlines = null });
            var result = document.ConvertToPdfWithEvidence(new ExcelPdfExportOptions {
                WorksheetLayout = ExcelPdfWorksheetLayoutMode.WorksheetCanvas, IncludeSheetHeadings = false, HeaderRowCount = 0
            });
            using var pdf = UglyToad.PdfPig.PdfDocument.Open(result.ToBytes());
            return (image.Bytes, image, pdf.GetPage(1).GetImages().Count());
        }
        var hidden = Export(withShape: true);
        Assert.Contains(hidden.Image.Diagnostics, item => item.Message.Contains("hidden rows or columns"));
        Assert.Equal(Export(withShape: false).Png, hidden.Png);
        Assert.Equal(0, hidden.PdfImages);
    }

    [Fact]
    public void QuarterTurnedShapeStaysInAPrintAreaHoldingItsAnchorCell() {
        using var document = ExcelDocument.Create();
        var sheet = document.AddSheet("Turned");
        sheet.Cell(2, 2).Value("Start");
        sheet.Cell(2, 3).Value("End");
        // The turned frame of a 120 by 80 shape at B2 starts on row 3, below the one-row print area.
        sheet.AddShape("B2", new ExcelShapeOptions {
            Width = OfficeLength.Pixels(120), Height = OfficeLength.Pixels(80), Rotation = 90, Fill = OfficeShapeFill.Picture(Png)
        });
        sheet.PageSetup.PrintArea = "B2:C2";
        var result = document.ConvertToPdfWithEvidence(new ExcelPdfExportOptions {
            WorksheetLayout = ExcelPdfWorksheetLayoutMode.WorksheetCanvas, IncludeSheetHeadings = false, HeaderRowCount = 0
        });
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(result.ToBytes());
        Assert.Single(pdf.GetPage(1).GetImages());
    }

    // Excel can keep an anchor in mc:AlternateContent. It has the same place in the drawing order as any other anchor.
    [Theory]
    [InlineData("http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing")]
    [InlineData("http://schemas.microsoft.com/office/drawing/2015/9/8/chartex")]
    public void ChartInAlternateContent_KeepsItsPlaceBetweenPictures(string required) {
        byte[] picture = OfficePngWriter.Encode(new OfficeRasterImage(4, 4, Gold));
        using var source = new MemoryStream();
        using (var created = ExcelDocument.Create()) {
            ExcelSheet sheet = created.AddSheet("Data");
            sheet.AddImage(1, 1, picture);
            sheet.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "Q1", "Q2" }, new[] { new OfficeSeries("North", new[] { 4d, 6d }) }), new ExcelChartOptions());
            sheet.AddImage(3, 3, picture);
            created.Save(source);
        }
        using (var package = new System.IO.Compression.ZipArchive(source, System.IO.Compression.ZipArchiveMode.Update, leaveOpen: true)) {
            var entry = package.Entries.Single(item => item.FullName.StartsWith("xl/drawings/drawing", StringComparison.Ordinal));
            XElement root;
            using (Stream input = entry.Open()) root = XElement.Load(input);
            XNamespace mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
            XElement anchor = root.Elements().Single(item => item.Elements().Any(child => child.Name.LocalName == "graphicFrame"));
            anchor.ReplaceWith(new XElement(mc + "AlternateContent", new XElement(mc + "Choice", new XAttribute("Requires", "v"), new XAttribute(XNamespace.Xmlns + "v", required), anchor),
                new XElement(mc + "Fallback", new XElement(root.Elements().First()))));
            string part = entry.FullName;
            entry.Delete();
            using Stream output = package.CreateEntry(part).Open();
            root.Save(output);
        }

        source.Position = 0;
        using ExcelDocument document = ExcelDocument.Load(source);
        ExcelSheet loaded = document.Sheets[0];
        Assert.Equal(1, Assert.Single(loaded.Charts).DrawingOrder);
        Assert.Equal((0, 2), (loaded.Images.First().DrawingOrder, loaded.Images.Last().DrawingOrder));
    }

    // The outer group doubles its members and the inner one keeps them, so the chart of 200 by 100 pixels at (40, 20) in the
    // inner group, which stands at (100, 50) in the outer one, shows as 400 by 200 pixels at (280, 140).
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void ChartInANestedGroup_IsDrawnWhereTheGroupShowsItAndInDrawingOrder(bool absolute) {
        const long pixel = 9525;
        using var source = new MemoryStream();
        using (var created = ExcelDocument.Create()) {
            ExcelSheet sheet = created.AddSheet("Data");
            sheet.PageSetup.Orientation = OfficePageOrientation.Landscape;
            sheet.DefaultColumnWidth(ExcelColumnWidth.Characters(9));
            // Heights between whole pixels do not move a drawing that is not anchored to cells.
            for (int row = 1; absolute && row <= 25; row++) sheet.SetExactRowHeight(row, OfficeLength.Points(15.3));
            sheet.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "Q1", "Q2" }, new[] { new OfficeSeries("North", new[] { 4d, 6d }) { Color = Gold } }),
                new ExcelChartOptions { Title = "NESTED" });
            created.Save(source);
        }
        using (var package = new System.IO.Compression.ZipArchive(source, System.IO.Compression.ZipArchiveMode.Update, leaveOpen: true)) {
            var entry = package.Entries.Single(item => item.FullName.StartsWith("xl/drawings/drawing", StringComparison.Ordinal));
            XElement root;
            using (Stream input = entry.Open()) root = XElement.Load(input);
            XNamespace xdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing", a = "http://schemas.openxmlformats.org/drawingml/2006/main";
            XElement Box(XName name, string prefix, long x, long y, long width, long height) => new(name,
                new XElement(a + (prefix + (prefix == "" ? "off" : "Off")), new XAttribute("x", x * pixel), new XAttribute("y", y * pixel)),
                new XElement(a + (prefix + (prefix == "" ? "ext" : "Ext")), new XAttribute("cx", width * pixel), new XAttribute("cy", height * pixel)));
            XElement Shape(string name, string color, long x, long y, long width, long height) => new(xdr + "sp",
                new XElement(xdr + "nvSpPr", new XElement(xdr + "cNvPr", new XAttribute("id", x + 50), new XAttribute("name", name)), new XElement(xdr + "cNvSpPr")),
                new XElement(xdr + "spPr", Box(a + "xfrm", "", x, y, width, height), new XElement(a + "prstGeom", new XAttribute("prst", "rect"), new XElement(a + "avLst")),
                    new XElement(a + "solidFill", new XElement(a + "srgbClr", new XAttribute("val", color)))));
            XElement Group(string name, XElement transform, XElement children, params object[] members) {
                transform.Add(children.Elements());
                return new XElement(xdr + "grpSp", new XElement(xdr + "nvGrpSpPr", new XElement(xdr + "cNvPr", new XAttribute("id", name.Length + 20), new XAttribute("name", name)),
                    new XElement(xdr + "cNvGrpSpPr")), new XElement(xdr + "grpSpPr", transform), members);
            }
            XElement anchor = root.Elements().Single(), frame = anchor.Element(xdr + "graphicFrame")!;
            frame.Element(xdr + "xfrm")!.ReplaceWith(Box(xdr + "xfrm", "", 40, 20, 200, 100));
            XElement inner = Group("Inner", Box(a + "xfrm", "", 100, 50, 300, 150), Box(a + "xfrm", "ch", 0, 0, 300, 150),
                Shape("Panel", "1F3864", 0, 0, 300, 150), frame, Shape("Note", "00B050", 260, 0, 20, 20));
            XElement outer = Group("Outer Group", Box(a + "xfrm", "", 0, 0, 800, 400), Box(a + "xfrm", "ch", 0, 0, 400, 200), inner);
            XElement extent = new(xdr + "ext", new XAttribute("cx", 800 * pixel), new XAttribute("cy", 400 * pixel));
            anchor.ReplaceWith(absolute
                ? new XElement(xdr + "absoluteAnchor", new XElement(xdr + "pos", new XAttribute("x", 0), new XAttribute("y", 0)), extent, outer, new XElement(xdr + "clientData"))
                : new XElement(xdr + "oneCellAnchor", new XElement(xdr + "from", new XElement(xdr + "col", 0), new XElement(xdr + "colOff", 0), new XElement(xdr + "row", 0), new XElement(xdr + "rowOff", 0)),
                    extent, outer, new XElement(xdr + "clientData")));
            string part = entry.FullName;
            entry.Delete();
            using Stream output = package.CreateEntry(part).Open();
            root.Save(output);
        }

        source.Position = 0;
        using ExcelDocument document = ExcelDocument.Load(source);
        ExcelRangeVisualInfo image = document.Sheets[0].Range("A1:P25").CreateVisualSnapshot(new ExcelImageExportOptions());
        Assert.Equal(new[] { ExcelVisualDrawingLayerKind.DrawingObject, ExcelVisualDrawingLayerKind.Chart, ExcelVisualDrawingLayerKind.DrawingObject },
            image.DrawingLayers.Select(layer => layer.Kind));
        ExcelVisualChart chart = Assert.Single(image.Charts);
        Assert.InRange(chart.X, 279D, 281D);
        Assert.InRange(chart.Y, 139D, 141D);
        Assert.InRange(chart.Width, 399D, 401D);
        Assert.InRange(chart.Height, 199D, 201D);
        Assert.DoesNotContain(image.Diagnostics, diagnostic => diagnostic.Message.Contains("group"));

        using var saved = new MemoryStream();
        OfficeConversionReport report = document.SaveAsPdf(saved, new ExcelPdfExportOptions());
        Assert.DoesNotContain(report.Diagnostics, diagnostic => diagnostic.Message.Contains("group"));
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(saved.ToArray());
        var page = pdf.GetPage(1);
        // The panel, the bars and the note, in the order they are painted. The chart is no longer under the panel.
        string[] painted = page.Paths.Where(path => path.IsFilled && path.FillColor != null)
            .Select(path => (int)Math.Round((double)path.FillColor!.ToRGBValues().g * 255D)).Where(green => green is 0x38 or 0xC0 or 0xB0).Distinct()
            .Select(green => green switch { 0x38 => "panel", 0xC0 => "bars", _ => "note" }).ToArray();
        Assert.Equal(new[] { "panel", "bars", "note" }, painted);
        // The chart has a white background of two thirds of the panel's height and starts 40 of the panel's 300 pixels down.
        var boxes = page.Paths.Where(path => path.IsFilled && path.FillColor != null).Select(path => (Green: (int)Math.Round((double)path.FillColor!.ToRGBValues().g * 255D), Box: path.GetBoundingRectangle()!.Value)).ToArray();
        var panel = boxes.First(box => box.Green == 0x38).Box;
        var background = boxes.First(box => box.Green == 0xFF && Math.Abs(box.Box.Height / panel.Height - 2D / 3D) < 0.02D).Box;
        Assert.Equal(40D / 300D, (panel.Top - background.Top) / panel.Height, 2);

        // The chart starts at the end of row 7, which counts as row 8 when rows are rounded to whole pixels. The cell that anchors the
        // group can lie outside the print area.
        document.Sheets[0].PageSetup.PrintArea = absolute ? "A7:P7" : "B3:P25";
        using var area = UglyToad.PdfPig.PdfDocument.Open(document.ToPdf(new ExcelPdfExportOptions()).ToBytes());
        Assert.Equal(!absolute, area.GetPages().SelectMany(shown => shown.Paths).Any(path => path.IsFilled && path.FillColor != null && (int)Math.Round((double)path.FillColor.ToRGBValues().g * 255D) == 0x38));
        Assert.Contains("NESTED", string.Concat(area.GetPages().SelectMany(shown => shown.Letters).Select(letter => letter.Value)));
    }
}
