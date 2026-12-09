using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ExcelImageLifecycleTests {
    private static readonly byte[] Png = OfficePngWriter.Encode(new OfficeRasterImage(4, 2, OfficeColor.SteelBlue));
    private static readonly byte[] OtherPng = OfficePngWriter.Encode(new OfficeRasterImage(3, 3, OfficeColor.Orange));

    [Fact]
    public void RemovingPictures_ReleasesOnlyUnsharedMediaAndFinallyTheDrawing() {
        using var output = new MemoryStream();
        using (var document = ExcelDocument.Create()) {
            ExcelSheet sheet = document.AddSheet("Pictures");
            var shared = new ExcelImageOptions { Deduplicate = true, Name = "First" };
            ExcelImage first = sheet.AddImage("A1", Png, shared);
            ExcelImage second = sheet.AddImage("D1", Png, new ExcelImageOptions { Deduplicate = true, Name = "Second" });
            ExcelImage linked = sheet.AddImage("G1:H4", OtherPng, new ExcelImageOptions { Name = "Linked" })
                .SetHyperlink(new Uri("https://example.com/report"));

            first.Remove();
            linked.Remove();

            Assert.Throws<InvalidOperationException>(() => first.Name);
            Assert.Equal(new[] { "Second" }, sheet.Images.Select(image => image.Name));
            Assert.Equal(Png, second.ToBytes());
            document.Save(output);
        }

        output.Position = 0;
        using (var saved = SpreadsheetDocument.Open(output, false)) {
            DrawingsPart drawing = saved.WorkbookPart!.WorksheetParts.Single().DrawingsPart!;
            Assert.Single(drawing.ImageParts);
            Assert.Empty(drawing.HyperlinkRelationships);
        }

        output.Position = 0;
        using var reopened = ExcelDocument.Load(output);
        reopened.Sheets[0].Images.Single().Remove();
        using var final = new MemoryStream(reopened.ToBytes());
        using var empty = SpreadsheetDocument.Open(final, false);
        WorksheetPart worksheet = empty.WorkbookPart!.WorksheetParts.Single();
        Assert.Null(worksheet.DrawingsPart);
        Assert.Null(worksheet.Worksheet.GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.Drawing>());
    }

    [Theory]
    [InlineData("image/jpeg")]
    [InlineData("image/svg+xml")]
    [InlineData("image/gif")]
    public void ReplacingAPicture_KeepsItsPlacementAndMetadataAfterSave(string replacementType) {
        byte[] replacement = replacementType switch {
            "image/jpeg" => OfficeJpegCodec.Encode(new OfficeRasterImage(5, 5, OfficeColor.Crimson)),
            "image/svg+xml" => System.Text.Encoding.UTF8.GetBytes(
                "<svg xmlns='http://www.w3.org/2000/svg' width='40' height='20'><rect width='40' height='20' fill='#1F3864'/></svg>"),
            _ => Convert.FromBase64String("R0lGODlhAQABAIAAAP///wAAACH5BAEAAAAALAAAAAABAAEAAAICRAEAOw==")
        };
        var link = new Uri("https://example.com/source");
        using var output = new MemoryStream();
        using (var document = ExcelDocument.Create()) {
            ExcelSheet sheet = document.AddSheet("Pictures");
            ExcelImage keeper = sheet.AddImage("J1", Png, new ExcelImageOptions { Deduplicate = true, Name = "Keeper" });
            ExcelImage picture = sheet.AddImage("B2:E9", Png, new ExcelImageOptions {
                Deduplicate = true, Name = "Logo", Description = "Company logo", Title = "Logo", Placement = ExcelImagePlacement.MoveOnly
            });
            picture.SetCropRatio(0.1, 0.2, 0.05, 0);
            picture.TransparencyPercent = 25;
            picture.SetHyperlink(link, "Open source");

            Assert.Same(picture, picture.ReplaceImage(replacement));
            Assert.Equal(Png, keeper.ToBytes());
            document.Save(output);
        }

        output.Position = 0;
        using (var reopened = ExcelDocument.Load(output)) {
            ExcelImage picture = reopened.Sheets[0].GetImage("Logo")!;
            Assert.Equal(replacementType, picture.ContentType);
            Assert.Equal(replacement, picture.ToBytes());
            Assert.Equal((2, 2, 6, 10), (picture.RowIndex, picture.ColumnIndex, picture.ToColumnIndex, picture.ToRowIndex));
            Assert.Equal(ExcelImagePlacement.MoveOnly, picture.Placement);
            Assert.Equal((0.1, 0.2, 0.05, 0d), (picture.CropLeftRatio, picture.CropTopRatio, picture.CropRightRatio, picture.CropBottomRatio));
            Assert.Equal(25, picture.TransparencyPercent);
            Assert.Equal(("Company logo", "Logo"), (picture.Description, picture.Title));
            Assert.Equal(link, picture.HyperlinkUri);
            Assert.Equal(Png, reopened.Sheets[0].GetImage("Keeper")!.ToBytes());
        }

        output.Position = 0;
        using var package = SpreadsheetDocument.Open(output, false);
        DrawingsPart drawing = package.WorkbookPart!.WorksheetParts.Single().DrawingsPart!;
        // The keeper's shared PNG stays; the replacement adds its own media, and an SVG also a PNG fallback.
        Assert.Equal(replacementType == "image/svg+xml" ? 3 : 2, drawing.ImageParts.Count());
        Assert.Single(drawing.HyperlinkRelationships);
    }
}
