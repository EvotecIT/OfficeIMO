using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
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
                Name = "Radial", Preset = OfficePresetShapeType.Ellipse,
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
                Name = "Link", Kind = ExcelConnectorKind.Elbow, LineColor = Navy, LineWidth = OfficeLength.Points(1.5),
                DashStyle = OfficeStrokeDashStyle.Dash, StartArrow = OfficeLineMarkerKind.Oval, EndArrow = OfficeLineMarkerKind.Triangle
            });
            ExcelConnector down = sheet.AddConnector(linear, pattern, new ExcelConnectorOptions { Name = "Down", Kind = ExcelConnectorKind.Curved });
            sheet.AddConnector(OfficeLength.Points(20), OfficeLength.Points(250), OfficeLength.Points(200), OfficeLength.Points(220),
                new ExcelConnectorOptions { Name = "Free" });
            sheet.GroupDrawings(new ExcelDrawingObject[] { pattern, picture, down }, "Lower");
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
        Assert.Equal((ExcelConnectorKind.Elbow, Navy, OfficeLength.Points(1.5), OfficeStrokeDashStyle.Dash),
            (link.Kind, link.LineColor!.Value, link.LineWidth, link.DashStyle));
        Assert.Equal((OfficeLineMarkerKind.Oval, OfficeLineMarkerKind.Triangle), (link.StartArrow, link.EndArrow));
        // The right side of the rectangle faces the left side of the ellipse.
        Assert.Equal(("Linear", 3, "Radial", 2), (link.StartShape!.Name, link.StartConnectionSite!.Value, link.EndShape!.Name, link.EndConnectionSite!.Value));
        ExcelConnector free = saved.GetConnector("Free")!;
        Assert.Equal((ExcelConnectorKind.Straight, (ExcelDrawingObject?)null), (free.Kind, free.StartShape));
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
        Assert.Equal((ExcelConnectorKind.Curved, "Linear", "Pattern"), (groupedDown.Kind, groupedDown.StartShape!.Name, groupedDown.EndShape!.Name));
        Assert.Equal("Lower", groupedDown.GetParentGroup()!.Name);
    }

    [Fact]
    public void ExcelForMacFillsConnectorsAndGroup_ReadThroughTheTypedModel() {
        string fixture = Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents",
            "ExcelPreservationCorpus", "excel-mac-shape-fills-connectors.xlsx");
        using var document = ExcelDocument.Load(fixture, new ExcelLoadOptions { AccessMode = DocumentAccessMode.ReadOnly });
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
        Assert.Equal(("Curve", ExcelConnectorKind.Curved), (curve.Name, curve.Kind));

        ExcelGroupShape flow = Assert.Single(sheet.Groups);
        Assert.Equal(new[] { "From", "To", "Elbow", "Straight" }, flow.Children.Select(child => child.Name));
        ExcelConnector elbow = Assert.IsType<ExcelConnector>(flow.Children[2]);
        Assert.Equal(ExcelConnectorKind.Elbow, elbow.Kind);
        Assert.Equal(("From", "To"), (elbow.StartShape!.Name, elbow.EndShape!.Name));
        Assert.Equal((3, 1), (elbow.StartConnectionSite!.Value, elbow.EndConnectionSite!.Value));
        Assert.Equal((OfficeColor.FromRgb(0xC0, 0, 0), OfficeLength.Points(2), OfficeLineMarkerKind.None, OfficeLineMarkerKind.Triangle),
            (elbow.LineColor!.Value, elbow.LineWidth, elbow.StartArrow, elbow.EndArrow));
        ExcelConnector straight = Assert.IsType<ExcelConnector>(flow.Children[3]);
        Assert.Equal((ExcelConnectorKind.Straight, OfficeStrokeDashStyle.Dash, OfficeLineMarkerKind.Oval), (straight.Kind, straight.DashStyle, straight.StartArrow));
    }

    [Fact]
    public void Groups_MoveResizeUngroupAndRemoveTogetherWithTheirDrawings() {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Groups");
        ExcelShape left = sheet.AddShape("B2:C3", new ExcelShapeOptions { Name = "Left", Fill = Gold });
        ExcelShape right = sheet.AddShape("E2:F3", new ExcelShapeOptions { Name = "Right", Fill = Navy });
        ExcelConnector link = sheet.AddConnector(left, right, new ExcelConnectorOptions { Name = "Link" });
        long rightWidth = right.Width.ToEmus();
        ExcelGroupShape pair = sheet.GroupDrawings(new ExcelDrawingObject[] { left, right, link }, "Pair");
        Assert.Throws<InvalidOperationException>(() => left.MoveTo(5, 5));
        Assert.Throws<ArgumentException>(() => sheet.GroupDrawings(new ExcelDrawingObject[] { left, pair }));

        pair.MoveTo(10, 3);
        pair.SetSize(OfficeLength.Emus(pair.Width.ToEmus() * 2), pair.Height);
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

        saved.GroupDrawings(saved.Shapes.Cast<ExcelDrawingObject>(), "Again").Remove();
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
        sheet.GroupDrawings(new ExcelDrawingObject[] { left, right }, "Pair");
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
        ExcelShape left = sheet.AddShape("B2:C3", new ExcelShapeOptions { Name = "Left" });
        ExcelShape right = sheet.AddShape("E2:F3", new ExcelShapeOptions { Name = "Right" });
        sheet.GroupDrawings(new ExcelDrawingObject[] { left, right }, "Pair");
        var output = new MemoryStream();
        document.Save(output);

        // Excel turns or mirrors every member with the group.
        using (SpreadsheetDocument package = SpreadsheetDocument.Open(output, true)) {
            DrawingsPart drawings = package.WorkbookPart!.WorksheetParts.Single().DrawingsPart!;
            var frame = drawings.WorksheetDrawing.Descendants<DocumentFormat.OpenXml.Drawing.Spreadsheet.GroupShape>().Single()
                .GroupShapeProperties!.TransformGroup!;
            if (transform == "rot") frame.Rotation = 5400000;
            else frame.HorizontalFlip = true;
            drawings.WorksheetDrawing.Save();
        }

        output.Position = 0;
        using var reopened = ExcelDocument.Load(output);
        ExcelSheet saved = reopened.Sheets[0];
        Assert.Throws<InvalidOperationException>(() => Assert.Single(saved.Groups).Ungroup());
        Assert.Equal(new[] { "Left", "Right" }, Assert.Single(saved.Groups).Children.Select(child => child.Name));
    }

    [Fact]
    public void ImageExport_DrawsGradientsConnectorsAndGroupsAndReportsPatternFills() {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Visual");
        ExcelShape first = sheet.AddShape("B2:C4", new ExcelShapeOptions { Name = "First", Fill = OfficeShapeFill.LinearGradient(90, Gold, Navy) });
        ExcelShape second = sheet.AddShape("F2:G4", new ExcelShapeOptions { Name = "Second", Fill = Gold });
        ExcelConnector link = sheet.AddConnector(first, second, new ExcelConnectorOptions {
            Name = "Link", Kind = ExcelConnectorKind.Elbow, LineColor = Navy, EndArrow = OfficeLineMarkerKind.Triangle
        });
        sheet.GroupDrawings(new ExcelDrawingObject[] { first, second, link }, "Flow");
        sheet.AddShape("B8:C10", new ExcelShapeOptions {
            Name = "Hatched", Fill = OfficeShapeFill.Patterned(OfficePresetPatternType.Cross, Navy, OfficeColor.White)
        });

        ExcelRange range = sheet.Range("A1:H12");
        ExcelRangeVisualInfo snapshot = range.CreateVisualSnapshot();
        Assert.Equal(new[] { "First", "Second", "Link" }, snapshot.DrawingObjects.Select(drawing => drawing.Name));
        ExcelVisualDrawingObject gradient = snapshot.DrawingObjects[0];
        Assert.Equal(OfficeShapeFillKind.LinearGradient, gradient.Fill!.Kind);
        ExcelVisualDrawingObject connector = snapshot.DrawingObjects[2];
        Assert.Equal(("bentConnector3", OfficeLineMarkerKind.Triangle), (connector.ShapePresetName, connector.EndArrow));
        // Grouped drawings keep their own places: the second shape starts at column F.
        Assert.True(snapshot.DrawingObjects[1].X > gradient.X + gradient.Width);
        OfficeImageExportDiagnostic unsupported = Assert.Single(snapshot.Diagnostics, diagnostic => diagnostic.Code == ExcelImageExportDiagnosticCodes.DrawingShapeUnsupported);
        Assert.Contains("pattern fills", unsupported.Message, StringComparison.Ordinal);

        OfficeImageExportResult png = range.ToImage(OfficeImageExportFormat.Png, new ExcelImageExportOptions { ShowGridlines = false });
        Assert.DoesNotContain(png.Diagnostics, diagnostic => diagnostic.Severity == OfficeImageExportDiagnosticSeverity.Error);
    }
}
