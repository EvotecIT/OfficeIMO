using System.Xml.Linq;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenDocument;
using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.OpenDocument;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenDocument;
using Xunit;
using OpenXmlCell = DocumentFormat.OpenXml.Spreadsheet.Cell;
using OpenXmlCellFormula = DocumentFormat.OpenXml.Spreadsheet.CellFormula;
using OpenXmlCellFormulaValues = DocumentFormat.OpenXml.Spreadsheet.CellFormulaValues;
using OpenXmlDrawing = DocumentFormat.OpenXml.Spreadsheet.Drawing;
using OpenXmlDrawingsPart = DocumentFormat.OpenXml.Packaging.DrawingsPart;
using OpenXmlExtendedChartPart = DocumentFormat.OpenXml.Packaging.ExtendedChartPart;
using OpenXmlExtendedChartSpace = DocumentFormat.OpenXml.Office2016.Drawing.ChartDrawing.ChartSpace;
using OpenXmlSpreadsheetDocument = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument;
using OpenXmlWorksheet = DocumentFormat.OpenXml.Spreadsheet.Worksheet;
using OpenXmlWorksheetDrawing = DocumentFormat.OpenXml.Drawing.Spreadsheet.WorksheetDrawing;

namespace OfficeIMO.OpenDocument.Converters.Tests;

public sealed class OpenDocumentConversionLossReportTests {
    [Fact]
    public void ExcelToOdsReportsNativeChartExParts() {
        string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
        try {
            using (ExcelDocument created = ExcelDocument.Create(filePath)) {
                created.AddSheet("Data").Cell(1, 1).Value(1d);
                created.Save();
            }

            using (OpenXmlSpreadsheetDocument spreadsheet = OpenXmlSpreadsheetDocument.Open(filePath, true)) {
                var worksheetPart = spreadsheet.WorkbookPart!.WorksheetParts.Single();
                OpenXmlDrawingsPart drawingsPart = worksheetPart.AddNewPart<OpenXmlDrawingsPart>();
                drawingsPart.WorksheetDrawing = new OpenXmlWorksheetDrawing();
                worksheetPart.Worksheet!.Append(new OpenXmlDrawing {
                    Id = worksheetPart.GetIdOfPart(drawingsPart)
                });
                worksheetPart.Worksheet.Save();

                OpenXmlExtendedChartPart chartPart = drawingsPart.AddNewPart<OpenXmlExtendedChartPart>();
                chartPart.ChartSpace = new OpenXmlExtendedChartSpace();
                chartPart.ChartSpace.Save();
            }

            using ExcelDocument source = ExcelDocument.Load(filePath);
            ExcelWorkbookInfo snapshot = source.Inspect();
            OdfConversionResult<OdsDocument> conversion = source.ConvertToOdsWithEvidence();

            Assert.Equal(1, snapshot.ChartPartCount);
            Assert.True(snapshot.HasCharts);
            Assert.Contains(conversion.Report.Mappings, mapping =>
                mapping.Feature == "charts"
                && mapping.Status == OdfConversionMappingStatus.Unsupported
                && mapping.Count == 1);
        } finally {
            if (File.Exists(filePath)) {
                File.Delete(filePath);
            }
        }
    }

    [Fact]
    public void ExcelToOdsReportsOfficeImoPivotBindingMetadataLoss() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet data = source.AddSheet("Data");
        data.Cell(1, 1).Value("Region");
        data.Cell(1, 2).Value("OrderDate");
        data.Cell(1, 3).Value("Sales");
        data.Cell(2, 1).Value("East");
        data.Cell(2, 2).Value(new DateTime(2026, 1, 2));
        data.Cell(2, 3).Value(10d);
        data.AddPivotTable("A1:C2", "E2", options: new ExcelPivotTableOptions {
            Name = "SalesPivot",
            RowFields = new[] { "Region" }
        });
        data.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(
                new[] { "East" },
                new[] { new OfficeSeries("Sales", new[] { 10d }) }), new OfficeIMO.Excel.ExcelChartOptions { Row = 8, Column = 1, Width = OfficeLength.Pixels(500), Height = OfficeLength.Pixels(300), Title = "Sales" });
        source.AddWorkbookSlicerCache(new ExcelSlicerCacheOptions {
            Name = "RegionSlicer",
            SourceName = "Region"
        });
        source.AddWorkbookTimelineCache(new ExcelTimelineCacheOptions {
            Name = "OrderTimeline",
            SourceName = "OrderDate"
        });

        OdfConversionResult<OdsDocument> conversion = source.ConvertToOdsWithEvidence();

        ExcelWorkbookInfo snapshot = source.Inspect();
        Assert.Equal(1, snapshot.ChartPartCount);
        Assert.Equal(1, snapshot.PivotTablePartCount);
        Assert.True(snapshot.HasCharts);
        Assert.True(snapshot.HasPivotTables);

        Assert.Contains(conversion.Report.Mappings, mapping =>
            mapping.Feature == "slicer-binding-metadata"
            && mapping.Status == OdfConversionMappingStatus.Unsupported
            && mapping.Count == 1);
        Assert.Contains(conversion.Report.Mappings, mapping =>
            mapping.Feature == "timeline-binding-metadata"
            && mapping.Status == OdfConversionMappingStatus.Unsupported
            && mapping.Count == 1);
        Assert.Contains(conversion.Report.Mappings, mapping =>
            mapping.Feature == "charts"
            && mapping.Status == OdfConversionMappingStatus.Approximated
            && mapping.Count == 1);
        Assert.Contains(conversion.Report.Mappings, mapping =>
            mapping.Feature == "pivot-tables"
            && mapping.Status == OdfConversionMappingStatus.Approximated
            && mapping.Count == 1);
        OdsDataPilotTable pivot = Assert.Single(conversion.Value.DataPilotTables);
        Assert.Equal("SalesPivot", pivot.Name);
    }

    [Theory]
    [InlineData(ExcelFileFormat.Xlsx, "XLSX")]
    [InlineData(ExcelFileFormat.Xls, "XLS")]
    [InlineData(ExcelFileFormat.Xlsb, "XLSB")]
    public void ExcelToOdsReportUsesActualSourceFormat(ExcelFileFormat format, string expectedLabel) {
        byte[] bytes;
        using (ExcelDocument created = ExcelDocument.Create()) {
            created.AddSheet("Data").Cell(1, 1).Value(1d);
            bytes = created.ToBytes(new OfficeIMO.Excel.ExcelSaveOptions{Format=format});
        }

        using ExcelDocument source = ExcelDocument.Load(new MemoryStream(bytes, writable: false));
        OdfConversionResult<OdsDocument> conversion = source.ConvertToOdsWithEvidence();

        Assert.Equal(format, source.SourceFormat);
        Assert.Equal(expectedLabel, conversion.Report.SourceFormat);
    }

    [Fact]
    public void ExcelFormulaConversionDoesNotRewriteQuotedCellLikeText() {
        using ExcelDocument source = ExcelDocument.Create(new MemoryStream());
        ExcelSheet sheet = source.AddSheet("Data");
        sheet.Cell(1, 1).Value("B2");
        sheet.Cell(1, 2).Formula("IF(A1=\"B2\",1,0)");

        OdfConversionResult<OdsDocument> conversion = source.ConvertToOdsWithEvidence();
        OdsDocument target = conversion.Value;

        Assert.Equal("of:=IF([.A1]=\"B2\";1;0)", target.GetSheet("Data")!.Cell(0, 1).Formula);

        target.GetSheet("Data")!.Cell(0, 2).Formula = "of:=IF([.A1]=\"[.B2]\";1;0)";
        OdfConversionResult<ExcelDocument> reverse = target.ConvertToExcelWithEvidence();
        using ExcelDocument roundTrip = reverse.Value;
        ExcelCellInfo reverseFormula = roundTrip.Inspect().Worksheets.Single().Cells
            .Single(cell => cell.Row == 1 && cell.Column == 3);
        Assert.Equal("IF(A1=\"[.B2]\",1,0)", reverseFormula.Formula);
    }

    [Fact]
    public void ExcelFormulaConversionMapsSheetQualifiedReferences() {
        using ExcelDocument source = ExcelDocument.Create(new MemoryStream());
        ExcelSheet data = source.AddSheet("Data");
        source.AddSheet("Other").Cell(1, 1).Value(1);
        source.AddSheet("Other Sheet").Cell(2, 2).Value(2);
        data.Cell(1, 1).Formula("SUM(Other!A1,'Other Sheet'!B2:C3)");

        OdfConversionResult<OdsDocument> conversion = source.ConvertToOdsWithEvidence();
        OdsDocument target = conversion.Value;

        Assert.Equal("of:=SUM([$'Other'.A1];[$'Other Sheet'.B2:$'Other Sheet'.C3])",
            target.GetSheet("Data")!.Cell(0, 0).Formula);
        OdfConversionResult<ExcelDocument> reverse = target.ConvertToExcelWithEvidence();
        using ExcelDocument roundTrip = reverse.Value;
        ExcelCellInfo formula = roundTrip.Inspect().Worksheets.Single(sheet => sheet.Name == "Data").Cells.Single();
        Assert.Equal("SUM('Other'!A1,'Other Sheet'!B2:C3)", formula.Formula);
    }

    [Fact]
    public void ExcelToOdsExpandsSharedFormulaFollowers() {
        string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
        try {
            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value(1d);
                sheet.Cell(2, 1).Value(2d);
                sheet.Cell(1, 2).Formula("A1+1");
                sheet.Cell(2, 2).Formula("A2+1");
                document.Save();
            }

            using (OpenXmlSpreadsheetDocument spreadsheet = OpenXmlSpreadsheetDocument.Open(filePath, true)) {
                OpenXmlWorksheet worksheet = spreadsheet.WorkbookPart!.WorksheetParts.Single().Worksheet
                    ?? throw new InvalidDataException("Worksheet is missing.");
                OpenXmlCell master = Assert.Single(worksheet.Descendants<OpenXmlCell>(), cell => cell.CellReference?.Value == "B1")!;
                OpenXmlCell follower = Assert.Single(worksheet.Descendants<OpenXmlCell>(), cell => cell.CellReference?.Value == "B2")!;
                master.CellFormula = new OpenXmlCellFormula("A1+1") {
                    FormulaType = OpenXmlCellFormulaValues.Shared,
                    SharedIndex = 0U,
                    Reference = "B1:B2"
                };
                follower.CellFormula = new OpenXmlCellFormula {
                    FormulaType = OpenXmlCellFormulaValues.Shared,
                    SharedIndex = 0U
                };
                worksheet.Save();
            }

            using ExcelDocument source = ExcelDocument.Load(filePath);
            OdsDocument converted = source.ToOds();
            Assert.Equal("of:=[.A2]+1", converted.GetSheet("Data")!.Cell(1, 1).Formula);
        } finally {
            if (File.Exists(filePath)) {
                File.Delete(filePath);
            }
        }
    }

    [Fact]
    public void OpenFormulaConversionMapsArgumentSeparatorsOutsideStrings() {
        OdsDocument source = OdsDocument.Create();
        OdsSheet sheet = source.AddSheet("Data");
        sheet.Cell(0, 0).Number(1);
        sheet.Cell(0, 1).Formula = "of:=IF([.A1]>0;\"yes;still\";\"no\")";

        OdfConversionResult<ExcelDocument> conversion = source.ConvertToExcelWithEvidence();
        using ExcelDocument target = conversion.Value;

        ExcelCellInfo formula = target.Inspect().Worksheets.Single().Cells
            .Single(cell => cell.Row == 1 && cell.Column == 2);
        Assert.Equal("IF(A1>0,\"yes;still\",\"no\")", formula.Formula);
    }

    [Fact]
    public void DuplicateSheetLocalExcelNamesAreDisambiguatedWithoutAborting() {
        using ExcelDocument source = ExcelDocument.Create(new MemoryStream());
        ExcelSheet first = source.AddSheet("First Sheet");
        ExcelSheet second = source.AddSheet("Second Sheet");
        first.Cell(1, 1).Value(1);
        second.Cell(1, 1).Value(2);
        first.SetNamedRange("LocalValue", "A1", save: false);
        second.SetNamedRange("LocalValue", "A1", save: false);
        first.Cell(1, 2).Formula("LocalValue");
        first.Cell(1, 3).Formula("'Second Sheet'!LocalValue");
        second.Cell(1, 2).Formula("LocalValue");

        OdfConversionResult<OdsDocument> conversion = source.ConvertToOdsWithEvidence();
        OdsDocument target = conversion.Value;

        Assert.Equal(2, target.NamedRanges.Count);
        Assert.Equal(2, target.NamedRanges.Select(named => named.Name).Distinct(StringComparer.Ordinal).Count());
        Assert.Contains(target.NamedRanges, named => named.CellRangeAddress.Contains("First Sheet"));
        Assert.Contains(target.NamedRanges, named => named.CellRangeAddress.Contains("Second Sheet"));
        Assert.Equal("of:=LocalValue", target.GetSheet("First Sheet")!.GetFormula(0, 1));
        Assert.Equal("of:=LocalValue__Second_Sheet", target.GetSheet("First Sheet")!.GetFormula(0, 2));
        Assert.Equal("of:=LocalValue__Second_Sheet", target.GetSheet("Second Sheet")!.GetFormula(0, 1));
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "sheet-local-named-ranges" &&
            mapping.Status == OdfConversionMappingStatus.Approximated && mapping.Count == 1);
    }

    [Fact]
    public void ExcelDefinedExpressionsThatAreNotRangesAreReportedAsUnsupported() {
        byte[] created;
        using (ExcelDocument workbook = ExcelDocument.Create(new MemoryStream())) {
            workbook.AddSheet("Data");
            created = workbook.ToBytes();
        }
        using var package = new MemoryStream();
        package.Write(created, 0, created.Length);
        using (var edit = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(package, true)) {
            edit.WorkbookPart!.Workbook!.DefinedNames = new DocumentFormat.OpenXml.Spreadsheet.DefinedNames(
                new DocumentFormat.OpenXml.Spreadsheet.DefinedName("0.2") { Name = "TaxRate" });
        }
        package.Position = 0;
        using ExcelDocument source = ExcelDocument.Load(package);
        ExcelSheet sheet = source.Sheets[0];
        sheet.Cell(1, 1).Formula("TaxRate*100");

        OdfConversionResult<OdsDocument> conversion = source.ConvertToOdsWithEvidence();

        Assert.Empty(conversion.Value.NamedRanges);
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "named-expressions" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported && mapping.Count == 1);
        Assert.Throws<OdfConversionLossException>(() => conversion.Report.RequireNoSkippedOrUnsupported());
        Assert.Throws<OdfConversionLossException>(() => source.ConvertToOdsWithEvidence(
            new ExcelOdsExportOptions {
                LossPolicy = OfficeLossPolicy.Fail
            }));
    }

    [Fact]
    public void AnInlinePictureControlKeepsItsPictureInOdt() {
        string path = Path.Combine(Path.GetTempPath(), "officeimo-odt-picture-control-" + Guid.NewGuid().ToString("N") + ".png");
        File.WriteAllBytes(path, OfficePngWriter.Encode(new OfficeRasterImage(1, 1, OfficeColor.FromRgb(12, 34, 56))));
        try {
            using WordDocument source = WordDocument.Create();
            source.AddParagraph("Logo: ").AddPictureControl(path, tag: "Logo");

            OdtParagraph paragraph = Assert.Single(source.ToOdt().Paragraphs);

            Assert.EndsWith(".png", Assert.Single(paragraph.Images).Path, StringComparison.OrdinalIgnoreCase);
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void WordAutomaticColorsAndTiffImagesDoNotAbortConversion() {
        using WordDocument source = WordDocument.Create();
        source.AddParagraph("Automatic color").RunColorValue = "auto";
        byte[] tiffBytes = OfficeTiffCodec.Encode(new OfficeRasterImage(
            1, 1, OfficeColor.FromRgb(12, 34, 56)));
        using var tiff = new MemoryStream(tiffBytes, writable: false);
        source.AddParagraph().AddImage(tiff, OfficeIMO.OfficeLength.Pixels(10), OfficeIMO.OfficeLength.Pixels(10), new OfficeIMO.Word.WordImageOptions { FileName = "unsupported.tiff" });

        OdfConversionResult<OdtDocument> conversion = source.ConvertToOdtWithEvidence();
        OdtDocument target = conversion.Value;

        Assert.Equal("Automatic color", target.Paragraphs.First().Text);
        Assert.Null(target.Paragraphs.First().Spans.Single().Color);
        OdtImage convertedImage = Assert.Single(target.Paragraphs.SelectMany(paragraph => paragraph.Images));
        Assert.EndsWith(".tiff", convertedImage.Path, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain(conversion.Report.Mappings, mapping => mapping.Feature == "images" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported);
    }

    [Theory]
    [InlineData("UklGRoQAAABXRUJQVlA4WAoAAAACAAAAAQAAAQAAQU5JTQYAAAAAAAAAAABBTk1GKAAAAAAAAAAAAAEAAAEAAGQAAAJWUDhMDwAAAC8BQAAABxD9j/4HIqL/AQBBTk1GKAAAAAAAAAAAAAEAAAEAAGQAAABWUDhMDwAAAC8BQAAABxDR//4HIqL/AQA=")]
    [InlineData("UklGRhIAAABXRUJQVlA4TAUAAAAvAAAAAAA=")]
    [InlineData("UklGRhYAAABXRUJQVlA4IAoAAAAAAACdASoBAAEA")]
    public void WebpImagesOutsideTheManagedDecoderSubsetAreReportedByOfficeToOpenDocumentBridges(string encodedWebp) {
        byte[] webp = Convert.FromBase64String(encodedWebp);
        byte[] png = OfficePngWriter.Encode(new OfficeRasterImage(1, 1, OfficeColor.White));
        Assert.False(OfficeWebpCodec.TryDecode(webp, out _));

        using WordDocument created = WordDocument.Create();
        using (var image = new MemoryStream(png, writable: false)) {
            created.AddParagraph().AddImage(image, OfficeIMO.OfficeLength.Pixels(10), OfficeIMO.OfficeLength.Pixels(10), new OfficeIMO.Word.WordImageOptions { FileName = "imported.png" });
        }
        using WordDocument word = WordPackageXml.EditSavedAndLoad(created, package => {
            using var image = new MemoryStream(webp, writable: false);
            package.MainDocumentPart!.ImageParts.Single().FeedData(image);
        });
        OdfConversionResult<OdtDocument> wordConversion = word.ConvertToOdtWithEvidence();
        Assert.Empty(wordConversion.Value.Paragraphs.SelectMany(paragraph => paragraph.Images));
        Assert.Contains(wordConversion.Report.Mappings, mapping => mapping.Feature == "images" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported && mapping.Count == 1);

        using PowerPointDocument seed = PowerPointDocument.Create(
            new MemoryStream(), new PowerPointCreateOptions());
        using (var image = new MemoryStream(png, writable: false)) {
            seed.AddSlide().AddImage(image);
        }
        using var fixture = new PowerPointPptxFixture(seed);
        using (var image = new MemoryStream(webp, writable: false)) {
            fixture.Package.PresentationPart!.SlideParts.Single().ImageParts.Single().FeedData(image);
        }
        using var presentation = fixture.Load();
        OdfConversionResult<OdpDocument> presentationConversion = presentation.ConvertToOdpWithEvidence();
        Assert.Empty(Assert.Single(presentationConversion.Value.Slides).Shapes.OfType<OdpImage>());
        Assert.Contains(presentationConversion.Report.Mappings, mapping => mapping.Feature == "images" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported && mapping.Count == 1);
    }

    [Fact]
    public void OpaqueLossyWebpImagesReachOpenDocumentBridges() {
        byte[] webp = Convert.FromBase64String("UklGRjwAAABXRUJQVlA4IDAAAADQAQCdASoCAAIAAUAmJaACdLoB+AADsAD+8ut//NgVzXPv9//S4P0uD9Lg/9KQAAA=");
        byte[] png = OfficePngWriter.Encode(new OfficeRasterImage(1, 1, OfficeColor.White));
        Assert.True(OfficeWebpCodec.TryDecode(webp, out _));

        using WordDocument created = WordDocument.Create();
        using (var image = new MemoryStream(png, writable: false)) {
            created.AddParagraph().AddImage(image, OfficeIMO.OfficeLength.Pixels(10), OfficeIMO.OfficeLength.Pixels(10), new OfficeIMO.Word.WordImageOptions { FileName = "imported.png" });
        }
        using WordDocument word = WordPackageXml.EditSavedAndLoad(created, package => {
            using var image = new MemoryStream(webp, writable: false);
            package.MainDocumentPart!.ImageParts.Single().FeedData(image);
        });
        OdfConversionResult<OdtDocument> wordConversion = word.ConvertToOdtWithEvidence();
        Assert.Single(wordConversion.Value.Paragraphs.SelectMany(paragraph => paragraph.Images));
        Assert.DoesNotContain(wordConversion.Report.Mappings, mapping => mapping.Feature == "images" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported);

        using PowerPointDocument seed = PowerPointDocument.Create(
            new MemoryStream(), new PowerPointCreateOptions());
        using (var image = new MemoryStream(png, writable: false)) {
            seed.AddSlide().AddImage(image);
        }
        using var fixture = new PowerPointPptxFixture(seed);
        using (var image = new MemoryStream(webp, writable: false)) {
            fixture.Package.PresentationPart!.SlideParts.Single().ImageParts.Single().FeedData(image);
        }
        using var presentation = fixture.Load();
        OdfConversionResult<OdpDocument> presentationConversion = presentation.ConvertToOdpWithEvidence();
        Assert.Single(Assert.Single(presentationConversion.Value.Slides).Shapes.OfType<OdpImage>());
        Assert.DoesNotContain(presentationConversion.Report.Mappings, mapping => mapping.Feature == "images" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported);
    }

    [Fact]
    public void OdtToWordPreservesRelativeLinksAndSkipsUnsupportedImages() {
        OdtDocument source = OdtDocument.Create();
        source.AddParagraph().AddHyperlink("Relative", "docs/page.html");
        byte[] png = OfficePngWriter.Encode(new OfficeRasterImage(1, 1, OfficeColor.White));
        byte[] webp = { 0x52, 0x49, 0x46, 0x46, 0x04, 0x00, 0x00, 0x00, 0x57, 0x45, 0x42, 0x50 };
        OdtImage image = source.AddParagraph("Image").AddImage(png, OfficeLength.Centimeters(1), OfficeLength.Centimeters(1), new OdtImageOptions { FileName = "pixel.png" });
        source.Package.AddOrReplaceEntry(image.Path, webp, "image/webp");

        OdfConversionResult<WordDocument> conversion = source.ConvertToWordWithEvidence();
        using WordDocument target = conversion.Value;

        WordRunInfo link = target.Inspect().Sections.SelectMany(section => section.Elements)
            .OfType<WordParagraphInfo>().Single(paragraph => paragraph.Text == "Relative").Runs.Single();
        Assert.Equal("docs/page.html", link.HyperlinkUri);
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "images" &&
            mapping.Status == OdfConversionMappingStatus.Skipped && mapping.Count == 1);
    }

    [Fact]
    public void UnavailableOdfImagesAreReportedWithoutAbortingOfficeExport() {
        XNamespace draw = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0";
        XNamespace xlink = "http://www.w3.org/1999/xlink";
        XNamespace office = "urn:oasis:names:tc:opendocument:xmlns:office:1.0";
        byte[] png = Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=");

        OdtDocument textSource = OdtDocument.Create();
        textSource.AddParagraph().AddImage(png, OfficeLength.Centimeters(1), OfficeLength.Centimeters(1), new OdtImageOptions { FileName = "missing.png" });
        OdtDocument brokenText = OpenBrokenFlat(textSource.ToFlatXml(), draw, xlink, office,
            stream => OdtDocument.Load(stream));
        OdfConversionResult<WordDocument> wordConversion = brokenText.ConvertToWordWithEvidence();
        using WordDocument word = wordConversion.Value;

        Assert.Contains(wordConversion.Report.Mappings, mapping => mapping.Feature == "images" &&
            mapping.Status == OdfConversionMappingStatus.Skipped && mapping.Count == 1);

        OdpDocument presentationSource = OdpDocument.Create();
        presentationSource.AddSlide("Broken").AddImage(png, OdfTestGeometry.Cm(1, 1, 2, 2), new OdfImageOptions { FileName = "missing.png" });
        OdpDocument brokenPresentation = OpenBrokenFlat(presentationSource.ToFlatXml(), draw, xlink, office,
            stream => OdpDocument.Load(stream));
        OdfConversionResult<PowerPointDocument> powerPointConversion = brokenPresentation.ConvertToPowerPointWithEvidence();
        using PowerPointDocument powerPoint = powerPointConversion.Value;

        Assert.Contains(powerPointConversion.Report.Mappings, mapping => mapping.Feature == "images" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported && mapping.Count == 1);
    }

    [Fact]
    public void IncompletePowerPointTiffImagesAreReportedWithoutAbortingConversion() {
        using PowerPointDocument source = PowerPointDocument.Create(new MemoryStream(), new PowerPointCreateOptions());
        PowerPointSlide slide = source.AddSlide();
        using var tiff = new MemoryStream(new byte[] { 0x49, 0x49, 0x2A, 0x00, 0x00, 0x00, 0x00, 0x00 });
        slide.AddImage(tiff);

        OdfConversionResult<OdpDocument> conversion = source.ConvertToOdpWithEvidence();
        OdpDocument target = conversion.Value;

        Assert.Empty(Assert.Single(target.Slides).Shapes.OfType<OdpImage>());
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "images" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported && mapping.Count == 1);
    }

    [Fact]
    public void OdtTrackedChangesAreReportedWhenConvertingToWord() {
        OdtDocument source = OdtDocument.Create();
        source.AddTrackedParagraphInsertion("Inserted", "Author");

        OdfConversionResult<OfficeIMO.Word.WordDocument> conversion = source.ConvertToWordWithEvidence();
        using OfficeIMO.Word.WordDocument target = conversion.Value;

        Assert.True(conversion.Report.HasLoss);
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "source-tracked-changes" && mapping.Status == OdfConversionMappingStatus.Unsupported);
    }

    [Fact]
    public void OdpAnimationsAreReportedWhenConvertingToPowerPoint() {
        OdpDocument source = OdpDocument.Create();
        OdpSlide slide = source.AddSlide("Animated");
        OdpRectangle shape = slide.AddRectangle(OdfTestGeometry.Cm(1, 1, 2, 2));
        slide.AddFadeInAnimation(shape, TimeSpan.FromSeconds(1));

        OdfConversionResult<PowerPointDocument> conversion = source.ConvertToPowerPointWithEvidence();
        using PowerPointDocument target = conversion.Value;

        Assert.True(conversion.Report.HasLoss);
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "source-presentation-animations" && mapping.Status == OdfConversionMappingStatus.Unsupported);
    }

    [Fact]
    public void OdsExpansionLimitStillCreatesEveryWorksheetAndReportsTruncation() {
        OdsDocument source = OdsDocument.Create();
        OdsSheet hidden = source.AddSheet("Hidden");
        hidden.Hidden = true;
        hidden.Cell(0, 0).Number(1);
        hidden.Cell(0, 1).Number(2);
        source.AddSheet("Visible").Cell(0, 0).Number(3);

        OdfConversionResult<ExcelDocument> conversion = source.ConvertToExcelWithEvidence(new OdsExcelExportOptions {
            MaxCells = 1
        });
        using ExcelDocument target = conversion.Value;

        Assert.Equal(2, target.Inspect().Worksheets.Count);
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "worksheets" && mapping.Count == 2);
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "expansion-limits" && mapping.Status == OdfConversionMappingStatus.Skipped);
    }

    [Fact]
    public void OdsToExcelKeepsOneWorksheetVisibleWhenEverySourceSheetIsHidden() {
        OdsDocument source = OdsDocument.Create();
        source.AddSheet("First").Hidden = true;
        source.AddSheet("Second").Hidden = true;

        OdfConversionResult<ExcelDocument> conversion = source.ConvertToExcelWithEvidence();
        using ExcelDocument target = conversion.Value;
        ExcelWorkbookInfo snapshot = target.Inspect();

        Assert.Empty(target.ValidateDocument());
        Assert.False(snapshot.Worksheets[0].Hidden);
        Assert.True(snapshot.Worksheets[0].IsActive);
        Assert.True(snapshot.Worksheets[1].Hidden);
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "worksheet-visibility" &&
            mapping.Status == OdfConversionMappingStatus.Approximated && mapping.Count == 1);
    }

    [Fact]
    public void ExcelToOdsReportsConfiguredCellAndStyleOmissions() {
        using ExcelDocument source = ExcelDocument.Create(new MemoryStream());
        ExcelSheet sheet = source.AddSheet("Data");
        sheet.Cell(1, 1).Value("One").Bold();
        sheet.Cell(1, 2).Value("Two").Bold();

        OdfConversionResult<OdsDocument> conversion = source.ConvertToOdsWithEvidence(new ExcelOdsExportOptions {
            IncludeBasicStyles = false,
            MaxCells = 1
        });
        OdsDocument target = conversion.Value;

        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "cell-styles" && mapping.Status == OdfConversionMappingStatus.Skipped);
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "expansion-limits" && mapping.Status == OdfConversionMappingStatus.Skipped);
    }

    private static T OpenBrokenFlat<T>(XDocument flat, XNamespace draw, XNamespace xlink, XNamespace office,
        Func<Stream, T> load) {
        XElement image = flat.Descendants(draw + "image").Single();
        image.SetAttributeValue(xlink + "href", "https://example.test/missing.png");
        image.Elements(office + "binary-data").Remove();
        var stream = new MemoryStream();
        flat.Save(stream);
        stream.Position = 0;
        try {
            return load(stream);
        } finally {
            stream.Dispose();
        }
    }
}
