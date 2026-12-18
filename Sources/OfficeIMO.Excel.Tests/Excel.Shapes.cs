using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ExcelShapeTests {
    private static readonly OfficeColor Navy = OfficeColor.FromRgb(0x1F, 0x38, 0x64);
    private static readonly OfficeColor Gold = OfficeColor.FromRgb(0xFF, 0xC0, 0x00);

    [Fact]
    public void AuthoredShapes_AreValidAndReadBackThroughTheTypedModel() {
        using var output = new MemoryStream();
        using (var document = ExcelDocument.Create()) {
            ExcelSheet sheet = document.AddSheet("Shapes");
            sheet.AddShape("B2", new ExcelShapeOptions {
                ShapeType = OfficePresetShapeType.RoundRectangle, Name = "Status", AltText = "Status badge",
                Width = OfficeLength.Points(120), Height = OfficeLength.Points(40), OffsetX = OfficeLength.Points(3),
                Fill = Gold, StrokeColor = Navy, StrokeWidth = OfficeLength.Points(2), StrokeDashStyle = OfficeStrokeDashStyle.Dash,
                Text = "On track", TextAlignment = OfficeAlignment.Center, TextVerticalAlignment = OfficeTextVerticalAlignment.Center,
                Rotation = 15, HorizontalFlip = true, TextDirection = OfficeDrawingTextDirection.Vertical270
            });
            sheet.AddShape("D6:H12", new ExcelShapeOptions {
                TextBox = true, Name = "Notes", Placement = ExcelDrawingPlacement.MoveOnly, Fill = OfficeColor.White, StrokeColor = Navy,
                TextRuns = new List<ExcelRichTextRun> {
                    new("Summary\n") { Bold = true, FontSize = OfficeLength.Points(14), Color = Navy, FontFamily = "Arial" },
                    new("Revenue grew ") { Italic = true },
                    new("12%") { Bold = true, Underline = true }
                }
            });
            sheet.AddShape(OfficeLength.Points(10), OfficeLength.Points(300), new ExcelShapeOptions {
                ShapeType = OfficePresetShapeType.Ellipse, Name = "Marker", Width = OfficeLength.Points(30), Height = OfficeLength.Points(30)
            });
            sheet.AddShape(OfficeLength.Points(10), OfficeLength.Points(360), new ExcelShapeOptions {
                ShapeType = OfficePresetShapeType.Line, Name = "Rule", Width = OfficeLength.Points(100), Height = OfficeLength.Zero
            });
            document.Save(output);
        }

        output.Position = 0;
        using (var package = SpreadsheetDocument.Open(output, false)) {
            Assert.Empty(new OpenXmlValidator().Validate(package));
        }

        output.Position = 0;
        using var reopened = ExcelDocument.Load(output);
        ExcelSheet saved = reopened.Sheets[0];
        Assert.Equal(new[] { "Status", "Notes", "Marker", "Rule" }, saved.Shapes.Select(shape => shape.Name));

        ExcelShape status = saved.GetShape("Status")!;
        Assert.Equal(OfficePresetShapeType.RoundRectangle, status.ShapeType);
        Assert.False(status.IsTextBox);
        Assert.Equal("Status badge", status.AltText);
        Assert.Equal((2, 2, OfficeLength.Points(3)), (status.RowIndex, status.ColumnIndex, status.OffsetX));
        Assert.Equal((OfficeLength.Points(120), OfficeLength.Points(40)), (status.Width, status.Height));
        Assert.Equal(Gold, status.Fill?.Color);
        Assert.Equal((Navy, OfficeLength.Points(2), OfficeStrokeDashStyle.Dash), (status.StrokeColor, status.StrokeWidth, status.StrokeDashStyle));
        Assert.Equal("On track", status.Text);
        Assert.Equal((OfficeAlignment.Center, OfficeTextVerticalAlignment.Center), (status.TextAlignment, status.TextVerticalAlignment));
        Assert.Equal(15, status.Rotation);
        Assert.Equal((true, false), (status.HorizontalFlip, status.VerticalFlip));
        Assert.Equal(OfficeDrawingTextDirection.Vertical270, status.TextDirection);

        ExcelShape notes = saved.GetShape("Notes")!;
        Assert.True(notes.IsTextBox);
        Assert.Equal((true, ExcelDrawingPlacement.MoveOnly, 9, 13), (notes.HasTwoCellAnchor, notes.Placement, notes.ToColumnIndex, notes.ToRowIndex));
        Assert.Equal("Summary\nRevenue grew 12%", notes.Text);
        IReadOnlyList<ExcelRichTextRun> runs = notes.TextRuns;
        Assert.Equal(new[] { "Summary\n", "Revenue grew ", "12%" }, runs.Select(run => run.Text));
        Assert.Equal((true, OfficeLength.Points(14), Navy, "Arial"), (runs[0].Bold, runs[0].FontSize!.Value, runs[0].Color!.Value, runs[0].FontFamily));
        Assert.Equal((true, false), (runs[1].Italic, runs[1].Bold));
        Assert.Equal((true, true), (runs[2].Bold, runs[2].Underline));

        ExcelShape marker = saved.GetShape("Marker")!;
        Assert.True(marker.TryGetAbsoluteAnchorBounds(out OfficeLength x, out OfficeLength y, out _, out _));
        Assert.Equal((OfficeLength.Points(10), OfficeLength.Points(300)), (x, y));
        Assert.Equal(OfficePresetShapeType.Ellipse, marker.ShapeType);
        Assert.Null(marker.Fill);
        Assert.False(marker.HasStroke);
        Assert.Equal(string.Empty, marker.Text);
        Assert.Null(marker.TextDirection);
        marker.VerticalFlip = true;
        Assert.True(marker.VerticalFlip);

        // A horizontal line has no height; its absolute bounds are still readable.
        Assert.True(saved.GetShape("Rule")!.TryGetAbsoluteAnchorBounds(out _, out OfficeLength ruleY, out OfficeLength ruleWidth, out OfficeLength ruleHeight));
        Assert.Equal((OfficeLength.Points(360), OfficeLength.Points(100), OfficeLength.Zero), (ruleY, ruleWidth, ruleHeight));
    }

    [Fact]
    public void ExcelAuthoredShapes_ReadAndEditThroughTheTypedModel() {
        string fixture = Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents",
            "ExcelPreservationCorpus", "excel-mac-shapes.xlsx");
        using var document = ExcelDocument.Load(fixture, new ExcelLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly });
        ExcelSheet sheet = document.Sheets[0];
        Assert.Equal(new[] { "Status", "Marker", "Notes", "Caption" }, sheet.Shapes.Select(shape => shape.Name));

        ExcelShape status = sheet.GetShape("Status")!;
        Assert.Equal(OfficePresetShapeType.RoundRectangle, status.ShapeType);
        Assert.Equal((2, 1, 5, 3), (status.RowIndex, status.ColumnIndex, status.ToRowIndex, status.ToColumnIndex));
        Assert.Equal(Gold, status.Fill?.Color);
        Assert.Equal((Navy, OfficeLength.Points(2), OfficeStrokeDashStyle.Dash), (status.StrokeColor, status.StrokeWidth, status.StrokeDashStyle));
        Assert.Equal("On track", status.Text);
        Assert.Equal(OfficeLength.Points(11), status.TextRuns.Single().FontSize);

        // The ellipse takes its paint from the shape style, resolved against the workbook theme.
        ExcelShape marker = sheet.GetShape("Marker")!;
        Assert.Equal(OfficePresetShapeType.Ellipse, marker.ShapeType);
        Assert.Equal(OfficeColor.FromRgb(0x15, 0x60, 0x82), marker.Fill?.Color);
        Assert.True(marker.HasStroke);
        Assert.Equal(string.Empty, marker.Text);

        Assert.Equal("Summary\nRevenue grew 12%", sheet.GetShape("Notes")!.Text);

        ExcelShape caption = sheet.GetShape("Caption")!;
        Assert.True(caption.IsTextBox);
        Assert.Equal(OfficeColor.White, caption.Fill?.Color);
        Assert.Equal(OfficeAlignment.Center, caption.TextAlignment);
        Assert.True(caption.TextRuns.Single().Italic);
        Assert.Throws<InvalidOperationException>(() => caption.Text = "Read-only");

        using var editable = ExcelDocument.Load(fixture);
        editable.Sheets[0].GetShape("Caption")!.Text = "Edited";
        using var reopened = ExcelDocument.Load(new MemoryStream(editable.ToBytes()));
        ExcelShape edited = reopened.Sheets[0].GetShape("Caption")!;
        Assert.Equal(("Edited", true, OfficeAlignment.Center), (edited.Text, edited.TextRuns.Single().Italic, edited.TextAlignment));
        Assert.Equal(Gold, reopened.Sheets[0].GetShape("Status")!.Fill?.Color);
    }

    [Fact]
    public void EditingShapes_ChangesTextPaintGeometryAndRemovesThem() {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Shapes");
        ExcelShape box = sheet.AddShape("B2", new ExcelShapeOptions {
            Name = "Box", Width = OfficeLength.Points(100), Height = OfficeLength.Points(50),
            TextRuns = new List<ExcelRichTextRun> { new("Draft") { Bold = true, Color = Navy } }
        });
        ExcelShape other = sheet.AddShape("H2", new ExcelShapeOptions { Name = "Other" });
        using var first = new MemoryStream(document.ToBytes());

        // The handle stays attached across a save.
        box.Text = "Final\nApproved";
        box.ShapeType = OfficePresetShapeType.Hexagon;
        box.Fill = Gold;
        box.StrokeColor = Navy;
        box.StrokeWidth = OfficeLength.Points(1.5);
        box.TextAlignment = OfficeAlignment.Right;
        box.MoveTo(5, 3, OfficeLength.Points(2));
        box.Size(OfficeLength.Points(150), OfficeLength.Points(60));
        other.Remove();
        Assert.Throws<InvalidOperationException>(() => other.Text);

        using var reopened = ExcelDocument.Load(new MemoryStream(document.ToBytes()));
        ExcelShape saved = Assert.Single(reopened.Sheets[0].Shapes);
        Assert.Equal(OfficePresetShapeType.Hexagon, saved.ShapeType);
        Assert.Equal("Final\nApproved", saved.Text);
        Assert.All(saved.TextRuns, run => Assert.True(run.Bold));
        Assert.Equal(Navy, saved.TextRuns[0].Color);
        Assert.Equal(OfficeAlignment.Right, saved.TextAlignment);
        Assert.Equal((Gold, Navy, OfficeLength.Points(1.5)), (saved.Fill?.Color, saved.StrokeColor, saved.StrokeWidth));
        Assert.Equal((5, 3, OfficeLength.Points(2)), (saved.RowIndex, saved.ColumnIndex, saved.OffsetX));
        Assert.Equal((OfficeLength.Points(150), OfficeLength.Points(60)), (saved.Width, saved.Height));

        saved.Fill = null;
        saved.StrokeColor = null;
        Assert.Null(saved.Fill);
        Assert.False(saved.HasStroke);
        saved.Remove();
        using var package = SpreadsheetDocument.Open(new MemoryStream(reopened.ToBytes()), false);
        Assert.Null(package.WorkbookPart!.WorksheetParts.Single().DrawingsPart);
    }
}
