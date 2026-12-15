using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;
using System.Globalization;
using System.Reflection;
using System.Text;
using System.Text.RegularExpressions;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using A = DocumentFormat.OpenXml.Drawing;
using X = DocumentFormat.OpenXml.Spreadsheet;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;
using Xunit;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Tests;

public partial class Excel {

    [Fact]
    public void SaveAsPdf_Rejects_Drawing_Anchors_Beyond_The_Resolver_Span() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfOversizedDrawingAnchor.xlsx");
        using (ExcelDocument source = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Drawings" })) {
            ExcelSheet sheet = source.Sheets[0];
            sheet.Cell(2, 2).Value("Visible cell");
            sheet.PageSetup.PrintArea = "B2";
            source.Save();
        }
        using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(workbookPath, true)) {
            WorksheetPart worksheet = spreadsheet.WorkbookPart!.WorksheetParts.Single();
            DrawingsPart drawings = worksheet.AddNewPart<DrawingsPart>();
            worksheet.Worksheet!.Append(new X.Drawing { Id = worksheet.GetIdOfPart(drawings) });
            drawings.WorksheetDrawing = new Xdr.WorksheetDrawing(new Xdr.TwoCellAnchor(
                new Xdr.FromMarker(new Xdr.ColumnId("1"), new Xdr.ColumnOffset("0"), new Xdr.RowId("1"), new Xdr.RowOffset("0")),
                new Xdr.ToMarker(new Xdr.ColumnId("3"), new Xdr.ColumnOffset("0"), new Xdr.RowId("1048575"), new Xdr.RowOffset("0")),
                new Xdr.Shape(
                    new Xdr.NonVisualShapeProperties(
                        new Xdr.NonVisualDrawingProperties { Id = 2U, Name = "Oversized drawing" },
                        new Xdr.NonVisualShapeDrawingProperties()),
                    new Xdr.ShapeProperties(new A.PresetGeometry { Preset = A.ShapeTypeValues.RoundRectangle }),
                    new Xdr.TextBody(new A.BodyProperties(), new A.ListStyle(), new A.Paragraph(new A.Run(new A.Text("Oversized drawing"))))),
                new Xdr.ClientData()));
            drawings.WorksheetDrawing.Save();
            worksheet.Worksheet.Save();
        }

        using var document = ExcelDocument.Load(workbookPath, new ExcelLoadOptions { AccessMode = DocumentAccessMode.ReadOnly });
        var result = document.ConvertToPdfWithEvidence(new ExcelPdfExportOptions {
            WorksheetLayout = ExcelPdfWorksheetLayoutMode.WorksheetCanvas,
            MaxRowsPerSheet = 1
        });
        Assert.Contains(result.Warnings, warning => warning.Code == "WorksheetDrawingObject"
            && warning.Message.Contains("anchor exceeds the supported span", StringComparison.Ordinal));
        using var pdf = PdfPigDocument.Open(result.ToBytes());
        Assert.Contains("Visible cell", pdf.GetPage(1).Text);
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Exports_Worksheet_Images() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfImages.xlsx");

        byte[] imageBytes = CreateMinimalRgbPng();
        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Images" })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value("ImageMarker");
            sheet.AddImage(2, 1, imageBytes, new OfficeIMO.Excel.ExcelImageOptions {
                ContentType = "image/png",
                Width = OfficeIMO.OfficeLength.Pixels(24),
                Height = OfficeIMO.OfficeLength.Pixels(16),
                Name = "Pdf Logo",
                Description = "PDF logo"
            });

            ExcelImage image = Assert.Single(sheet.Images);
            Assert.Equal("Pdf Logo", image.Name);
            Assert.Equal("PDF logo", image.Description);
            Assert.Equal(2, image.RowIndex);
            Assert.Equal(1, image.ColumnIndex);
            Assert.Equal(24, image.Width.ToPixels());
            Assert.Equal(16, image.Height.ToPixels());
            Assert.Equal("image/png", image.ContentType);
            Assert.Equal(imageBytes, image.ToBytes());

            document.Save();

            bytes = document.ToPdf(new ExcelPdfExportOptions {
                IncludeSheetHeadings = false,
                HeaderRowCount = 0
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        Assert.Contains("ImageMarker", pdf.GetPage(1).Text);

        var extractedImages = PdfCore.PdfImageExtractor.ExtractImages(bytes);
        var extractedImage = Assert.Single(extractedImages);
        Assert.Equal(1, extractedImage.PageNumber);
        Assert.Equal("png", extractedImage.FileExtension);
        Assert.Equal("image/png", extractedImage.ContentType);
        Assert.True(extractedImage.IsImageFile);
        Assert.Equal(1, extractedImage.Width);
        Assert.Equal(1, extractedImage.Height);
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Preserves_Worksheet_Image_Rotation() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfRotatedImage.xlsx");

        byte[] imageBytes = CreateMinimalRgbPng();
        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Images" })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value("ImageMarker");
            sheet.AddImage(2, 1, imageBytes, new OfficeIMO.Excel.ExcelImageOptions {
                ContentType = "image/png",
                Width = OfficeIMO.OfficeLength.Pixels(24),
                Height = OfficeIMO.OfficeLength.Pixels(16),
                Name = "Rotated Logo"
            }).Rotation(30);
            document.Save();

            bytes = document.ToPdf(new ExcelPdfExportOptions {
                IncludeSheetHeadings = false,
                HeaderRowCount = 0
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        PdfCore.PdfImagePlacement placement = Assert.Single(PdfCore.PdfImageExtractor.ExtractImagePlacements(bytes));
        Assert.False(placement.IsAxisAligned);
        Assert.True(placement.B < 0);
        Assert.True(placement.C > 0);
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Filters_Images_Anchored_To_Hidden_Cells() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfHiddenCellImages.xlsx");

        byte[] imageBytes = CreateMinimalRgbPng();
        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Images" })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value("VisibleMarker");
            sheet.Cell(2, 1).Value("HiddenImageMarker");
            sheet.AddImage(2, 1, imageBytes, new OfficeIMO.Excel.ExcelImageOptions {
                ContentType = "image/png",
                Width = OfficeIMO.OfficeLength.Pixels(24),
                Height = OfficeIMO.OfficeLength.Pixels(16),
                Name = "Hidden Logo",
                Description = "Hidden logo"
            });
            sheet.RowHidden(2, true);
            document.Save();

            bytes = document.ToPdf(new ExcelPdfExportOptions {
                IncludeSheetHeadings = false
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = pdf.GetPage(1).Text;
        Assert.Contains("VisibleMarker", text);
        Assert.DoesNotContain("HiddenImageMarker", text);
        Assert.Empty(PdfCore.PdfImageExtractor.ExtractImages(bytes));
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Warns_And_Skips_Invalid_Worksheet_Image_Bytes() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfInvalidImageBytes.xlsx");
        byte[] invalidPngBytes = new byte[] {
            137, 80, 78, 71, 13, 10, 26, 10,
            0, 0, 0, 13,
            73, 72, 68, 82,
            0, 0, 0, 1,
            0, 0, 0, 1,
            16, 2, 0, 0, 0,
            0, 0, 0, 0,
            0, 0, 0, 0,
            73, 69, 78, 68,
            0, 0, 0, 0
        };
        var options = new ExcelPdfExportOptions {
            IncludeSheetHeadings = false
        };

        byte[] bytes;
        PdfCore.PdfDocumentConversionResult result;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Images" })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value("ImageMarker");
            sheet.AddImage(2, 1, invalidPngBytes, new OfficeIMO.Excel.ExcelImageOptions {
                ContentType = "image/png",
                Width = OfficeIMO.OfficeLength.Pixels(24),
                Height = OfficeIMO.OfficeLength.Pixels(16),
                Name = "Invalid PNG"
            });
            document.Save();

            result = document.ConvertToPdfWithEvidence(options);
            bytes = result.ToBytes();
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        Assert.Contains("ImageMarker", pdf.GetPage(1).Text);
        Assert.Empty(PdfCore.PdfImageExtractor.ExtractImages(bytes));
        Assert.Contains(result.Warnings, warning => warning.Source == "Images" && warning.Code == "worksheet-image");
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Warns_And_Skips_Worksheet_Image_When_Declared_Type_Differs_From_Bytes() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfMismatchedImageType.xlsx");
        var options = new ExcelPdfExportOptions {
            IncludeSheetHeadings = false
        };

        byte[] bytes;
        PdfCore.PdfDocumentConversionResult result;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Images" })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value("ImageMarker");
            sheet.AddImage(2, 1, CreateMinimalRgbPng(), new OfficeIMO.Excel.ExcelImageOptions {
                ContentType = "image/jpeg",
                Width = OfficeIMO.OfficeLength.Pixels(24),
                Height = OfficeIMO.OfficeLength.Pixels(16),
                Name = "Declared JPEG"
            });
            document.Save();

            result = document.ConvertToPdfWithEvidence(options);
            bytes = result.ToBytes();
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        Assert.Contains("ImageMarker", pdf.GetPage(1).Text);
        Assert.Empty(PdfCore.PdfImageExtractor.ExtractImages(bytes));
        Assert.Contains(result.Warnings, warning =>
            warning.Source == "Images" &&
            warning.Code == "worksheet-image" &&
            warning.Message.Contains("Image bytes were declared as JPEG but were detected as Png.", StringComparison.Ordinal));
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Positions_Worksheet_Images_At_Drawing_Anchors() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfAnchoredImageCell.xlsx");

        byte[] imageBytes = CreateMinimalRgbPng();
        byte[] bytes;
        using (ExcelDocument created = ExcelDocument.Create(new MemoryStream(), new ExcelCreateOptions { FirstSheetName = "Images" }))
        // The placement assertions use Calibri 11 character-width units.
        using (ExcelDocument document = SdkPackageSnapshot.EditAndLoad(created, package => {
            Font nativeFont = package.WorkbookPart!.WorkbookStylesPart!.Stylesheet.Fonts!.Elements<Font>().First();
            nativeFont.FontName!.Val = "Calibri";
            nativeFont.FontSize!.Val = 11D;
        })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value("Label");
            sheet.Cell(1, 2).Value("Visual");
            sheet.Cell(2, 1).Value("BeforeRow");
            sheet.Cell(3, 1).Value("AnchorRow");
            sheet.Cell(4, 1).Value("AfterRow");
            sheet.AddImage(3, 2, imageBytes, new OfficeIMO.Excel.ExcelImageOptions {
                ContentType = "image/png",
                Width = OfficeIMO.OfficeLength.Pixels(72),
                Height = OfficeIMO.OfficeLength.Pixels(72),
                Name = "Anchored Cell Image"
            });
            document.Save(workbookPath);

            bytes = document.ToPdf(new ExcelPdfExportOptions {
                IncludeSheetHeadings = false,
                HeaderRowCount = 1,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(420),OfficeIMO.OfficeLength.Points(360)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(24)),
                PdfOptions = { TextFallbacks = PdfCore.PdfTextFallbackFeatures.None }
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        UglyToad.PdfPig.Content.Page page = pdf.GetPage(1);
        double beforeRowY = FindWordStartY(page, "BeforeRow");
        double anchoredRowY = FindWordStartY(page, "AnchorRow");
        double afterRowY = FindWordStartY(page, "AfterRow");

        double gapBeforeAnchoredRow = beforeRowY - anchoredRowY;
        double gapAfterAnchoredRow = anchoredRowY - afterRowY;
        Assert.InRange(Math.Abs(gapAfterAnchoredRow - gapBeforeAnchoredRow), 0D, 2D);

        var extractedImage = Assert.Single(PdfCore.PdfImageExtractor.ExtractImages(bytes));
        Assert.Equal(1, extractedImage.PageNumber);
        Assert.Equal("image/png", extractedImage.ContentType);
        PdfCore.PdfImagePlacement placement = Assert.Single(PdfCore.PdfImageExtractor.ExtractImagePlacements(bytes));
        Assert.InRange(placement.X, 70D, 74D);
        Assert.InRange(placement.Y, 250D, 254D);
        Assert.InRange(placement.Width, 53D, 55D);
        Assert.InRange(placement.Height, 53D, 55D);
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_FlowTable_Mode_Embeds_Images_In_Anchored_Cells() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfFlowAnchoredImageCell.xlsx");
        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Images" })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value("Label");
            sheet.Cell(1, 2).Value("Visual");
            sheet.Cell(2, 1).Value("BeforeImageRow");
            sheet.Cell(3, 1).Value("AnchoredImageRow");
            sheet.Cell(4, 1).Value("AfterImageRow");
            sheet.AddImage(3, 2, CreateMinimalRgbPng(), new OfficeIMO.Excel.ExcelImageOptions {
                ContentType = "image/png",
                Width = OfficeIMO.OfficeLength.Pixels(72),
                Height = OfficeIMO.OfficeLength.Pixels(72),
                Name = "Anchored Cell Image"
            });
            document.Save();

            bytes = document.ToPdf(new ExcelPdfExportOptions {
                WorksheetLayout = ExcelPdfWorksheetLayoutMode.FlowTable,
                IncludeSheetHeadings = false,
                HeaderRowCount = 1,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(420),OfficeIMO.OfficeLength.Points(360)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(24))
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        UglyToad.PdfPig.Content.Page page = pdf.GetPage(1);
        double beforeRowY = FindWordStartY(page, "BeforeImageRow");
        double anchoredRowY = FindWordStartY(page, "AnchoredImageRow");
        double afterRowY = FindWordStartY(page, "AfterImageRow");

        Assert.True(
            anchoredRowY - afterRowY > beforeRowY - anchoredRowY + 20D,
            "Flow compatibility mode should retain the historic in-cell image layout.");
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Renders_A_Paginated_Image_Only_On_Its_Owning_Page() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfPaginatedImage.xlsx");
        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Images" })) {
            ExcelSheet sheet = document.Sheets[0];
            for (int row = 1; row <= 45; row++) {
                sheet.Cell(row, 1).Value("Row " + row.ToString(CultureInfo.InvariantCulture));
            }
            sheet.AddImage(42, 2, CreateMinimalRgbPng(), new OfficeIMO.Excel.ExcelImageOptions {
                ContentType = "image/png",
                Width = OfficeIMO.OfficeLength.Pixels(48),
                Height = OfficeIMO.OfficeLength.Pixels(32),
                Name = "Late page image"
            });
            document.Save();

            bytes = document.ToPdf(new ExcelPdfExportOptions {
                IncludeSheetHeadings = false,
                HeaderRowCount = 1,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(300),OfficeIMO.OfficeLength.Points(220)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(24))
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        Assert.True(pdf.NumberOfPages > 1);
        PdfCore.PdfExtractedImage image = Assert.Single(PdfCore.PdfImageExtractor.ExtractImages(bytes));
        Assert.Equal(pdf.NumberOfPages, image.PageNumber);
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Positions_Terminal_Media_After_The_Final_Body_Chunk() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfTerminalMedia.xlsx");
        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Images" })) {
            ExcelSheet sheet = document.Sheets[0];
            for (int row = 1; row <= 45; row++) {
                sheet.Cell(row, 1).Value("Row " + row.ToString(CultureInfo.InvariantCulture));
            }
            sheet.AddImage(55, 2, CreateMinimalRgbPng(), new OfficeIMO.Excel.ExcelImageOptions {
                ContentType = "image/png",
                Width = OfficeIMO.OfficeLength.Pixels(72),
                Height = OfficeIMO.OfficeLength.Pixels(32),
                Name = "Terminal image"
            });
            document.Save();

            bytes = document.ToPdf(new ExcelPdfExportOptions {
                IncludeSheetHeadings = false,
                HeaderRowCount = 1,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(300),OfficeIMO.OfficeLength.Points(220)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(24))
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        PdfCore.PdfImagePlacement image = Assert.Single(PdfCore.PdfImageExtractor.ExtractImagePlacements(bytes));
        Assert.Equal(pdf.NumberOfPages, image.PageNumber);
        Assert.True(
            image.Width > 20D,
            "Terminal media should be scaled against the final body chunk, not the entire repeated-header worksheet.");
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Preserves_Separate_Anchors_On_A_Media_Only_Sheet() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfMediaOnlyAnchors.xlsx");
        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Images" })) {
            ExcelSheet sheet = document.Sheets[0];
            byte[] image = CreateMinimalRgbPng();
            sheet.AddImage(2, 2, image, new OfficeIMO.Excel.ExcelImageOptions {
                ContentType = "image/png",
                Width = OfficeIMO.OfficeLength.Pixels(24),
                Height = OfficeIMO.OfficeLength.Pixels(16),
                Name = "Upper image"
            });
            sheet.AddImage(8, 4, image, new OfficeIMO.Excel.ExcelImageOptions {
                ContentType = "image/png",
                Width = OfficeIMO.OfficeLength.Pixels(24),
                Height = OfficeIMO.OfficeLength.Pixels(16),
                Name = "Lower image"
            });
            document.Save();

            bytes = document.ToPdf(new ExcelPdfExportOptions {
                IncludeSheetHeadings = false,
                HeaderRowCount = 0,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(360),OfficeIMO.OfficeLength.Points(300)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(24))
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        IReadOnlyList<PdfCore.PdfImagePlacement> placements = PdfCore.PdfImageExtractor.ExtractImagePlacements(bytes);
        Assert.Equal(2, placements.Count);
        Assert.True(Math.Abs(placements[0].X - placements[1].X) > 20D);
        Assert.True(Math.Abs(placements[0].Y - placements[1].Y) > 20D);
    }

}
