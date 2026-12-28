using System.Text;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;
using Xunit;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Tests;

public sealed class ExcelDrawingPictureExportTests {
    private static readonly byte[] Red = new OfficeRasterImage(2, 2, OfficeColor.Red).ToBytes(OfficeImageExportFormat.Png);

    [Fact]
    public void DirectSvgBlipRepeatsAtItsOwnSizeInBothExports() {
        var svg = Encoding.UTF8.GetBytes("<svg xmlns='http://www.w3.org/2000/svg' width='12' height='12'>" +
            "<rect width='6' height='12' fill='red'/><rect x='6' width='6' height='12' fill='blue'/></svg>");
        using var document = ExcelDocument.Create();
        var sheet = document.AddSheet("Tiles");
        sheet.AddShape("A1", new ExcelShapeOptions {
            Width = OfficeLength.Pixels(72), Height = OfficeLength.Pixels(24),
            Fill = OfficeShapeFill.Picture(svg, "image/svg+xml", tile: true)
        });
        // Imported documents can reference the SVG itself instead of a fallback PNG.
        var bytes = PackageEntries.RewriteXml(document.ToBytes(), "xl/drawings/drawing1.xml", root => {
            XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
            XNamespace r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
            var blip = root.Descendants(a + "blip").Single();
            var vector = blip.Descendants().Single(e => e.Name.LocalName == "svgBlip");
            blip.SetAttributeValue(r + "embed", vector.Attribute(r + "embed")!.Value);
            blip.Element(a + "extLst")!.Remove();
        });
        using var loaded = ExcelDocument.Load(new MemoryStream(bytes));
        var png = loaded.Sheets[0].Range("A1:C3").ToImage(new ExcelImageExportOptions {
            Format = OfficeImageExportFormat.Png, Gridlines = null
        });
        Assert.True(OfficeRasterImageDecoder.TryDecode(png.Bytes, out var raster));
        Assert.Equal(OfficeColor.Red, raster!.GetPixel(3, 5));
        Assert.Equal(OfficeColor.Blue, raster.GetPixel(9, 5));
        Assert.Equal(OfficeColor.Red, raster.GetPixel(15, 5));
        var pdf = loaded.ConvertToPdfWithEvidence(new ExcelPdfExportOptions()).ToBytes();
        using var reader = UglyToad.PdfPig.PdfDocument.Open(pdf);
        var image = Assert.Single(reader.GetPage(1).GetImages());
        Assert.Equal(72, image.WidthInSamples);
        Assert.Equal(24, image.HeightInSamples);
    }

    [Fact]
    public void FillStaysInsideAnOutlineThatStartsAwayFromTheCornerOfItsFrame() {
        using var document = ExcelDocument.Create();
        var sheet = document.AddSheet("Plus");
        sheet.AddShape("A1", new ExcelShapeOptions {
            ShapeType = OfficePresetShapeType.MathPlus, Width = OfficeLength.Pixels(100), Height = OfficeLength.Pixels(100), Fill = OfficeShapeFill.Picture(Red)
        });
        var png = sheet.Range("A1:E10").ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Png, Gridlines = null });
        Assert.True(OfficeRasterImageDecoder.TryDecode(png.Bytes, out var raster));
        // The bars reach from 13 to 87 pixels and are 24 pixels wide.
        foreach (int place in new[] { 20, 50, 80 }) {
            Assert.Equal(OfficeColor.Red, raster!.GetPixel(place, 50));
            Assert.Equal(OfficeColor.Red, raster.GetPixel(50, place));
        }
        Assert.NotEqual(OfficeColor.Red, raster!.GetPixel(6, 50));
        Assert.NotEqual(OfficeColor.Red, raster.GetPixel(30, 30));
    }

    [Fact]
    public void UnsupportedPictureDoesNotPreventTheNextPictureFromPrinting() {
        using var document = ExcelDocument.Create();
        var sheet = document.AddSheet("Mixed");
        sheet.AddShape("A1:B3", new ExcelShapeOptions { Name = "Damaged", Fill = OfficeShapeFill.Picture(Red) });
        var blue = new OfficeRasterImage(3, 3, OfficeColor.Blue).ToBytes(OfficeImageExportFormat.Png);
        sheet.AddShape("D1:E3", new ExcelShapeOptions { Fill = OfficeShapeFill.Picture(blue) });
        var bytes = document.ToBytes();
        string badPart = PackageEntries.Names(bytes).Single(path => path.EndsWith(".png", StringComparison.OrdinalIgnoreCase)
            && PackageEntries.ReadBytes(bytes, path).SequenceEqual(Red));
        using var loaded = ExcelDocument.Load(new MemoryStream(PackageEntries.Replace(bytes, badPart, new byte[] { 1, 2, 3 })));
        var pdf = loaded.ToPdf(null, out OfficeConversionReport report)
            .ToBytes(new PdfCore.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        var omission = Assert.Single(report.Diagnostics, item => item.Code == "worksheet-drawing-object");
        Assert.Equal(OfficeConversionLossKind.Omission, omission.LossKind);
        Assert.Contains("Damaged", omission.Message);
        using var reader = UglyToad.PdfPig.PdfDocument.Open(pdf);
        Assert.Equal(3, Assert.Single(reader.GetPage(1).GetImages()).WidthInSamples);
    }

    [Fact]
    public void AbsolutePicturesStayAtTheSheetOriginWhenHiddenCellsArePrinted() {
        using var document = ExcelDocument.Create();
        var sheet = document.AddSheet("Origin");
        sheet.Cell(1, 1).Value("Start");
        sheet.Cell(6, 4).Value("End");
        sheet.RowHidden(1, true);
        sheet.ColumnHidden(1, true);
        sheet.PageSetup.PrintArea = "A1:D6";
        sheet.AddImage(OfficeLength.Zero, OfficeLength.Zero, Red, new ExcelImageOptions {
            Width = OfficeLength.Points(12), Height = OfficeLength.Points(12)
        });
        var pdf = document.ConvertToPdfWithEvidence(new ExcelPdfExportOptions {
            WorksheetFeatures = ExcelPdfWorksheetFeatures.All & ~ExcelPdfWorksheetFeatures.HiddenRowsAndColumns,
            IncludeSheetHeadings = false, HeaderRowCount = 0,
            PageSize = new OfficePageSize(OfficeLength.Points(420), OfficeLength.Points(360)),
            Margins = OfficeInsets.Uniform(OfficeLength.Points(24))
        }).ToBytes();
        var placement = Assert.Single(PdfCore.PdfImageExtractor.ExtractImagePlacements(pdf));
        Assert.Equal(24D, placement.X, 2);
        Assert.Equal(324D, placement.Y, 2);
    }

    [Fact]
    public void QuarterTurnedPictureCoversItsCellAnchorInThePdf() {
        using var document = ExcelDocument.Create();
        var sheet = document.AddSheet("Turned");
        sheet.Cell(1, 1).Value("Start");
        foreach (double rotation in new[] { 0D, 90D }) {
            sheet.AddImage(1, 2, Red, new ExcelImageOptions {
                Width = OfficeLength.Points(rotation == 0 ? 20 : 60), Height = OfficeLength.Points(rotation == 0 ? 60 : 20), Rotation = rotation
            });
        }
        var placements = PdfCore.PdfImageExtractor.ExtractImagePlacements(
            document.ConvertToPdfWithEvidence(new ExcelPdfExportOptions { IncludeSheetHeadings = false }).ToBytes());
        // A 60 by 20 picture turned upright covers the same 20 by 60 area as an upright one in the same cell.
        Assert.Equal(2, placements.Count);
        Assert.Equal(placements[0].X, placements[1].X, 1);
        Assert.Equal(placements[0].Y, placements[1].Y, 1);
    }

    [Fact]
    public void OutputPixelLimitDoesNotRejectALargerSourceTile() {
        using var document = ExcelDocument.Create();
        var sheet = document.AddSheet("Tile");
        var tile = new OfficeRasterImage(256, 256, OfficeColor.Blue).ToBytes(OfficeImageExportFormat.Png);
        sheet.AddShape("A1", new ExcelShapeOptions {
            Width = OfficeLength.Pixels(16), Height = OfficeLength.Pixels(16), Fill = OfficeShapeFill.Picture(tile, tile: true)
        });
        var image = sheet.Range("A1").ToImage(new ExcelImageExportOptions {
            Format = OfficeImageExportFormat.Png, Gridlines = null, MaxRasterPixels = 20_000
        });
        Assert.DoesNotContain(image.Diagnostics, item => item.Message.Contains("tile"));
        Assert.True(OfficeRasterImageDecoder.TryDecode(image.Bytes, out var raster));
        Assert.Equal(OfficeColor.Blue, raster!.GetPixel(8, 8));
    }
}
