using System.Reflection;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using A = DocumentFormat.OpenXml.Drawing;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;
using Xunit;

namespace OfficeIMO.Tests {
    public class ExcelSheetNameValidationAndPreflightTests {
        [Fact]
        public void AddWorksheet_Default_SanitizesInvalidCharsAndDuplicates() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using (var doc = ExcelDocument.Create(path)) {
                var first = doc.AddSheet("Q4:Revenue/Forecast?*");
                var second = doc.AddSheet("Q4:Revenue/Forecast?*");

                Assert.Equal("Q4_Revenue_Forecast", first.Name);
                Assert.Equal("Q4_Revenue_Forecast (2)", second.Name);
            }
            File.Delete(path);
        }

        [Fact]
        public void AddWorksheet_Default_BlankNamesUseUniqueExcelStyleSheetNames() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using (var doc = ExcelDocument.Create(path)) {
                var first = doc.AddSheet();
                var second = doc.AddSheet("   ");
                var third = doc.AddSheet("???");

                Assert.Equal("Sheet1", first.Name);
                Assert.Equal("Sheet2", second.Name);
                Assert.Equal("Sheet3", third.Name);
            }
            File.Delete(path);
        }

        [Fact]
        public void GetOrCreateSheet_Sanitize_ReusesExistingSanitizedSheet() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using (var doc = ExcelDocument.Create(path)) {
                var created = doc.AddSheet("Data??");
                var resolved = doc.GetOrAddSheet("Data??");

                Assert.Single(doc.Sheets);
                Assert.Equal(created.Name, resolved.Name);
                Assert.Equal("Data", resolved.Name);
            }
            File.Delete(path);
        }

        [Fact]
        public void AddWorksheet_Sanitize_InvalidCharsAndDuplicate() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using (var doc = ExcelDocument.Create(path)) {
                var s1 = doc.AddSheet("Q4:Revenue/Forecast?*", ExcelSheetNameValidationMode.Sanitize);
                // invalid characters replaced, trimmed; consecutive underscores collapsed by sanitizer
                Assert.Equal("Q4_Revenue_Forecast", s1.Name.Trim());

                var s2 = doc.AddSheet("Q4:Revenue/Forecast?*", ExcelSheetNameValidationMode.Sanitize);
                Assert.NotEqual(s1.Name, s2.Name);
                Assert.EndsWith("(2)", s2.Name);
            }
            File.Delete(path);
        }

        [Fact]
        public void AddWorksheet_Strict_ThrowsOnInvalidOrDuplicate() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using (var doc = ExcelDocument.Create(path)) {
                // Invalid chars
                Assert.Throws<ArgumentException>(() => doc.AddSheet("Bad:Name", ExcelSheetNameValidationMode.Strict));

                // Valid then duplicate
                var s1 = doc.AddSheet("Data", ExcelSheetNameValidationMode.Strict);
                Assert.NotNull(s1);
                Assert.Throws<ArgumentException>(() => doc.AddSheet("Data", ExcelSheetNameValidationMode.Strict));
            }
            File.Delete(path);
        }

        [Fact]
        public void RenameWorksheet_StrictSetter_ThrowsOnInvalidOrDuplicate() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using (var doc = ExcelDocument.Create(path)) {
                var alpha = doc.AddSheet("Alpha", ExcelSheetNameValidationMode.Strict);
                var beta = doc.AddSheet("Beta", ExcelSheetNameValidationMode.Strict);

                Assert.Throws<ArgumentException>(() => alpha.Name = "Bad:Name");
                Assert.Throws<ArgumentException>(() => beta.Name = "Alpha");

                alpha.Name = "alpha";
                Assert.Equal("alpha", alpha.Name);
            }
            File.Delete(path);
        }

        // The engine's worksheet markup without its cells, read without saving (a save runs preflight).
        private static Worksheet ReadWorksheetMarkup(ExcelSheet sheet) =>
            new Worksheet(System.Text.Encoding.UTF8.GetString(sheet.WorksheetMetadataRoot.OuterXml()));

        [Fact]
        public void Preflight_RemovesEmptyAndOrphanedWorksheetElements() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using (var doc = ExcelDocument.Create(path)) {
                doc.AddSheet("Preflight");

                // Write the problematic structures into a saved copy and run preflight on the loaded workbook.
                using ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(doc, package => {
                    var ws = package.WorkbookPart!.WorksheetParts.First().Worksheet;

                    // 1) Empty Hyperlinks
                    ws.AppendChild(new Hyperlinks());

                    // 2) Empty MergeCells
                    ws.AppendChild(new MergeCells());

                    // 3) Orphaned Drawing ref
                    ws.AppendChild(new DocumentFormat.OpenXml.Spreadsheet.Drawing { Id = "rId999" });

                    // 4) Orphaned LegacyDrawingHeaderFooter ref
                    ws.AppendChild(new LegacyDrawingHeaderFooter { Id = "rId998" });

                    // 5) TableParts with invalid/duplicate ids
                    var parts = ws.Elements<TableParts>().FirstOrDefault();
                    if (parts == null) { parts = new TableParts(); ws.Append(parts); }
                    parts.Append(new TablePart { Id = "rId100" }); // invalid
                    parts.Append(new TablePart { Id = "rId100" }); // duplicate
                    parts.Count = (uint)parts.Elements<TablePart>().Count();
                });

                // Run preflight via public API
                edited.PreflightWorkbook();

                // Read the engine's worksheet markup without saving, which would run preflight again.
                Worksheet repaired = ReadWorksheetMarkup(edited.Sheets[0]);
                Assert.Null(repaired.Elements<Hyperlinks>().FirstOrDefault());
                Assert.Null(repaired.Elements<MergeCells>().FirstOrDefault());
                Assert.Null(repaired.Elements<DocumentFormat.OpenXml.Spreadsheet.Drawing>().FirstOrDefault());
                Assert.Null(repaired.Elements<LegacyDrawingHeaderFooter>().FirstOrDefault());

                var partsAfter = repaired.Elements<TableParts>().FirstOrDefault();
                Assert.Null(partsAfter); // all invalid/duplicate removed → container dropped
            }
            File.Delete(path);
        }

        [Fact]
        public void Preflight_RemovesEmptyValidationContainersBeforeSave() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            string savePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");

            using (var doc = ExcelDocument.Create(path)) {
                var sheet = doc.AddSheet("Preflight");

                using (ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(doc, package => {
                    var wsPart = package.WorkbookPart!.WorksheetParts.First();
                    var ws = wsPart.Worksheet;

                    var dataValidations = new DataValidations();
                    dataValidations.SetAttribute(new OpenXmlAttribute("count", string.Empty, "5"));
                    ws.AppendChild(dataValidations);

                    var ignoredErrors = new IgnoredErrors();
                    ignoredErrors.SetAttribute(new OpenXmlAttribute("count", string.Empty, "3"));
                    ws.AppendChild(ignoredErrors);
                    ws.AppendChild(new CustomSheetViews());
                    ws.AppendChild(new ConditionalFormatting());

                    ws.Save();
                })) {
                    edited.Save(savePath, new ExcelSaveOptions { FastPackageWriter = false, SafePreflight = true });
                }
            }

            using (var package = SpreadsheetDocument.Open(savePath, false)) {
                var wsPart = package.WorkbookPart!.WorksheetParts.First();
                var ws = wsPart.Worksheet;

                Assert.Null(ws.Elements<DataValidations>().FirstOrDefault());
                Assert.Null(ws.Elements<IgnoredErrors>().FirstOrDefault());
                Assert.Empty(ws.Elements<CustomSheetViews>());
                Assert.Empty(ws.Elements<ConditionalFormatting>());
            }

            File.Delete(path);
            File.Delete(savePath);
        }

        [Fact]
        public void Preflight_RemovesEmptyCommentArtifactsBeforeSave() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            string savePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");

            using (var doc = ExcelDocument.Create(path)) {
                var sheet = doc.AddSheet("CommentsPreflight");

                using (ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(doc, package => {
                    var wsPart = package.WorkbookPart!.WorksheetParts.First();
                    var ws = wsPart.Worksheet;

                    var commentsPart = wsPart.AddNewPart<WorksheetCommentsPart>();
                    commentsPart.Comments = new Comments(new Authors(), new CommentList());
                    commentsPart.Comments.Save();

                    var vmlPart = wsPart.AddNewPart<VmlDrawingPart>();
                    using (var stream = vmlPart.GetStream(FileMode.Create, FileAccess.Write)) {
                        using var writer = new StreamWriter(stream);
                        writer.Write("<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" xmlns:x=\"urn:schemas-microsoft-com:office:excel\" />");
                    }

                    var legacy = ws.GetFirstChild<LegacyDrawing>();
                    if (legacy != null) {
                        legacy.Remove();
                    }

                    ws.Append(new LegacyDrawing { Id = wsPart.GetIdOfPart(vmlPart) });
                    ws.Save();
                })) {
                    edited.PreflightWorkbook();
                    edited.Save(savePath, new ExcelSaveOptions { ForceFullCalculationOnOpen = true });
                }
            }

            using (var package = SpreadsheetDocument.Open(savePath, false)) {
                var wsPart = package.WorkbookPart!.WorksheetParts.First();
                var ws = wsPart.Worksheet;

                Assert.Null(wsPart.WorksheetCommentsPart);
                Assert.Empty(wsPart.VmlDrawingParts);
                Assert.Null(ws.Elements<LegacyDrawing>().FirstOrDefault());
            }

            using (var reopened = ExcelDocument.Load(savePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(reopened.ValidateDocument());
            }

            File.Delete(path);
            File.Delete(savePath);
        }

        [Fact]
        public void Preflight_RemovesStaleHeaderFooterPictureArtifactsBeforeSave() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            string savePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");

            using (var doc = ExcelDocument.Create(path)) {
                var sheet = doc.AddSheet("HeaderFooterPreflight");

                using (ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(doc, package => {
                    var wsPart = package.WorkbookPart!.WorksheetParts.First();
                    var ws = wsPart.Worksheet;

                    ws.AppendChild(new HeaderFooter {
                        OddHeader = new OddHeader("&CPlain header")
                    });

                    var vmlPart = wsPart.AddNewPart<VmlDrawingPart>();
                    using (var stream = vmlPart.GetStream(FileMode.Create, FileAccess.Write)) {
                        using var writer = new StreamWriter(stream);
                        writer.Write("<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" xmlns:x=\"urn:schemas-microsoft-com:office:excel\" />");
                    }

                    ws.Append(new LegacyDrawingHeaderFooter { Id = wsPart.GetIdOfPart(vmlPart) });
                    ws.Save();
                })) {
                    edited.PreflightWorkbook();
                    edited.Save(savePath);
                }
            }

            using (var package = SpreadsheetDocument.Open(savePath, false)) {
                var wsPart = package.WorkbookPart!.WorksheetParts.First();
                var ws = wsPart.Worksheet;

                Assert.Empty(wsPart.VmlDrawingParts);
                Assert.Null(ws.Elements<LegacyDrawingHeaderFooter>().FirstOrDefault());
            }

            using (var reopened = ExcelDocument.Load(savePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(reopened.ValidateDocument());
            }

            File.Delete(path);
            File.Delete(savePath);
        }

        [Fact]
        public void Preflight_RemovesConditionalFormattingWithoutRangesBeforeSave() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            string savePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");

            using (var doc = ExcelDocument.Create(path)) {
                var sheet = doc.AddSheet("ConditionalFormattingPreflight");

                using (ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(doc, package => {
                    var wsPart = package.WorkbookPart!.WorksheetParts.First();
                    var ws = wsPart.Worksheet;

                    var conditional = new ConditionalFormatting();
                    conditional.Append(new ConditionalFormattingRule {
                        Type = ConditionalFormatValues.CellIs,
                        Priority = 1
                    });
                    ws.AppendChild(conditional);
                    ws.Save();
                })) {
                    edited.PreflightWorkbook();
                    edited.Save(savePath);
                }
            }

            using (var package = SpreadsheetDocument.Open(savePath, false)) {
                var wsPart = package.WorkbookPart!.WorksheetParts.First();
                Assert.Empty(wsPart.Worksheet.Elements<ConditionalFormatting>());
            }

            using (var reopened = ExcelDocument.Load(savePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(reopened.ValidateDocument());
            }

            File.Delete(path);
            File.Delete(savePath);
        }

        [Fact]
        public void Preflight_NormalizesConditionalFormattingPrioritiesBeforeSave() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            string savePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");

            using (var doc = ExcelDocument.Create(path)) {
                var sheet = doc.AddSheet("ConditionalFormattingPriority");

                using (ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(doc, package => {
                    var wsPart = package.WorkbookPart!.WorksheetParts.First();
                    var ws = wsPart.Worksheet;

                    var first = new ConditionalFormatting {
                        SequenceOfReferences = new ListValue<StringValue> { InnerText = "A1:A2" }
                    };
                    first.Append(new ConditionalFormattingRule {
                        Type = ConditionalFormatValues.CellIs,
                        Priority = 9
                    });

                    var second = new ConditionalFormatting {
                        SequenceOfReferences = new ListValue<StringValue> { InnerText = "B1:B2" }
                    };
                    second.Append(new ConditionalFormattingRule {
                        Type = ConditionalFormatValues.ColorScale,
                        Priority = 9
                    });

                    ws.Append(first);
                    ws.Append(second);
                    ws.Save();
                })) {
                    edited.PreflightWorkbook();
                    edited.Save(savePath);
                }
            }

            using (var package = SpreadsheetDocument.Open(savePath, false)) {
                var wsPart = package.WorkbookPart!.WorksheetParts.First();
                var priorities = wsPart.Worksheet.Descendants<ConditionalFormattingRule>()
                    .Select(rule => rule.Priority?.Value)
                    .ToList();

                Assert.Equal(new int?[] { 9, 10 }, priorities);
            }

            using (var reopened = ExcelDocument.Load(savePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(reopened.ValidateDocument());
            }

            File.Delete(path);
            File.Delete(savePath);
        }

        [Fact]
        public void Preflight_RemovesEmptyWorksheetDrawingBeforeSave() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            string savePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");

            using (var doc = ExcelDocument.Create(path)) {
                var sheet = doc.AddSheet("DrawingPreflight");

                using (ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(doc, package => {
                    var wsPart = package.WorkbookPart!.WorksheetParts.First();
                    var ws = wsPart.Worksheet;

                    var drawingPart = wsPart.AddNewPart<DrawingsPart>();
                    drawingPart.WorksheetDrawing = new Xdr.WorksheetDrawing();
                    ws.Append(new DocumentFormat.OpenXml.Spreadsheet.Drawing { Id = wsPart.GetIdOfPart(drawingPart) });
                    ws.Save();
                })) {
                    edited.PreflightWorkbook();
                    edited.Save(savePath);
                }
            }

            using (var package = SpreadsheetDocument.Open(savePath, false)) {
                var wsPart = package.WorkbookPart!.WorksheetParts.First();
                Assert.Null(wsPart.DrawingsPart);
                Assert.Null(wsPart.Worksheet.Elements<DocumentFormat.OpenXml.Spreadsheet.Drawing>().FirstOrDefault());
            }

            using (var reopened = ExcelDocument.Load(savePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(reopened.ValidateDocument());
            }

            File.Delete(path);
            File.Delete(savePath);
        }

        [Fact]
        public void Preflight_RemovesWorksheetDrawingAnchorWithMissingImageRelationshipBeforeSave() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            string savePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");

            using (var doc = ExcelDocument.Create(path)) {
                var sheet = doc.AddSheet("BrokenDrawing");

                using (ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(doc, package => {
                    var wsPart = package.WorkbookPart!.WorksheetParts.First();
                    var ws = wsPart.Worksheet;

                    var drawingPart = wsPart.AddNewPart<DrawingsPart>();
                    drawingPart.WorksheetDrawing = new Xdr.WorksheetDrawing(
                        new Xdr.OneCellAnchor(
                            new Xdr.FromMarker(
                                new Xdr.ColumnId("0"),
                                new Xdr.ColumnOffset("0"),
                                new Xdr.RowId("0"),
                                new Xdr.RowOffset("0")
                            ),
                            new Xdr.Extent { Cx = 9525, Cy = 9525 },
                            new Xdr.Picture(
                                new Xdr.NonVisualPictureProperties(
                                    new Xdr.NonVisualDrawingProperties { Id = 1U, Name = "Broken Picture" },
                                    new Xdr.NonVisualPictureDrawingProperties()
                                ),
                                new Xdr.BlipFill(
                                    new A.Blip { Embed = "rIdMissing" },
                                    new A.Stretch(new A.FillRectangle())
                                ),
                                new Xdr.ShapeProperties(
                                    new A.Transform2D(
                                        new A.Offset { X = 0, Y = 0 },
                                        new A.Extents { Cx = 9525, Cy = 9525 }
                                    ),
                                    new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle }
                                )
                            ),
                            new Xdr.ClientData()
                        )
                    );
                    drawingPart.WorksheetDrawing.Save();
                    ws.Append(new DocumentFormat.OpenXml.Spreadsheet.Drawing { Id = wsPart.GetIdOfPart(drawingPart) });
                    ws.Save();
                })) {
                    edited.PreflightWorkbook();
                    edited.Save(savePath);
                }
            }

            using (var package = SpreadsheetDocument.Open(savePath, false)) {
                var wsPart = package.WorkbookPart!.WorksheetParts.First();
                Assert.Null(wsPart.DrawingsPart);
                Assert.Null(wsPart.Worksheet.Elements<DocumentFormat.OpenXml.Spreadsheet.Drawing>().FirstOrDefault());
            }

            using (var reopened = ExcelDocument.Load(savePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(reopened.ValidateDocument());
            }

            File.Delete(path);
            File.Delete(savePath);
        }

        [Fact]
        public void Preflight_RemovesBlankBuiltInDefinedNamesBeforeSave() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            string savePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");

            using (var doc = ExcelDocument.Create(path)) {
                doc.AddSheet("Data");
                using (ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(doc, package => {
                    var workbook = package.WorkbookPart!.Workbook;
                    workbook.DefinedNames = new DefinedNames(
                        new DefinedName { Name = "_xlnm.Print_Area", LocalSheetId = 0U, Text = string.Empty },
                        new DefinedName { Name = "_xlnm.Print_Titles", LocalSheetId = 0U, Text = "   " }
                    );
                    workbook.Save();
                })) {
                    edited.PreflightWorkbook();
                    edited.Save(savePath);
                }
            }

            using (var package = SpreadsheetDocument.Open(savePath, false)) {
                Assert.Null(package.WorkbookPart!.Workbook.DefinedNames);
            }

            using (var reopened = ExcelDocument.Load(savePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(reopened.ValidateDocument());
            }

            File.Delete(path);
            File.Delete(savePath);
        }

        [Fact]
        public void Preflight_RemovesBuiltInDefinedNamesPointingToWrongSheetBeforeSave() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            string savePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");

            using (var doc = ExcelDocument.Create(path)) {
                doc.AddSheet("Data");
                doc.AddSheet("Summary");
                using (ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(doc, package => {
                    var workbook = package.WorkbookPart!.Workbook;
                    workbook.DefinedNames = new DefinedNames(
                        new DefinedName { Name = "_xlnm.Print_Area", LocalSheetId = 0U, Text = "'Summary'!$A$1:$B$2" },
                        new DefinedName { Name = "_xlnm.Print_Titles", LocalSheetId = 0U, Text = "'Summary'!$1:$1,'Summary'!$A:$A" }
                    );
                    workbook.Save();
                })) {
                    edited.PreflightWorkbook();
                    edited.Save(savePath);
                }
            }

            using (var package = SpreadsheetDocument.Open(savePath, false)) {
                Assert.Null(package.WorkbookPart!.Workbook.DefinedNames);
            }

            using (var reopened = ExcelDocument.Load(savePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(reopened.ValidateDocument());
            }

            File.Delete(path);
            File.Delete(savePath);
        }

        [Fact]
        public void Preflight_RemovesWorksheetAutoFilterConflictingWithTableBeforeSave() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            string savePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");

            using (var doc = ExcelDocument.Create(path)) {
                var sheet = doc.AddSheet("Filters");
                sheet.Cell(1, 1).Value("Name");
                sheet.Cell(1, 2).Value("Value");
                sheet.Cell(2, 1).Value("A");
                sheet.Cell(2, 2).Value(1d);
                sheet.Cell(3, 1).Value("B");
                sheet.Cell(3, 2).Value(2d);
                sheet.AddTable("A1:B3", hasHeaderRow: true, name: "FilterTable", style: OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2, includeAutoFilter: true);

                using (ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(doc, package => {
                    var wsPart = package.WorkbookPart!.WorksheetParts.First();
                    var ws = wsPart.Worksheet;

                    ws.AppendChild(new AutoFilter {
                        Reference = "A1:B3"
                    });
                    ws.Save();
                })) {
                    edited.PreflightWorkbook();
                    edited.Save(savePath);
                }
            }

            using (var package = SpreadsheetDocument.Open(savePath, false)) {
                var wsPart = package.WorkbookPart!.WorksheetParts.First();
                Assert.Null(wsPart.Worksheet.Elements<AutoFilter>().FirstOrDefault());
                var tablePart = wsPart.TableDefinitionParts.Single();
                Assert.Equal("A1:B3", tablePart.Table!.AutoFilter!.Reference!.Value);
            }

            using (var reopened = ExcelDocument.Load(savePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(reopened.ValidateDocument());
            }

            File.Delete(path);
            File.Delete(savePath);
        }

        [Fact]
        public void Preflight_RemovesWorksheetAutoFilterOverlappingTableBeforeSave() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            string savePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");

            using (var doc = ExcelDocument.Create(path)) {
                var sheet = doc.AddSheet("Filters");
                sheet.Cell(1, 1).Value("Name");
                sheet.Cell(1, 2).Value("Value");
                sheet.Cell(2, 1).Value("A");
                sheet.Cell(2, 2).Value(1d);
                sheet.Cell(3, 1).Value("B");
                sheet.Cell(3, 2).Value(2d);
                sheet.Cell(4, 1).Value("C");
                sheet.Cell(4, 2).Value(3d);
                sheet.AddTable("A1:B3", hasHeaderRow: true, name: "FilterTable", style: OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2, includeAutoFilter: true);

                using (ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(doc, package => {
                    var wsPart = package.WorkbookPart!.WorksheetParts.First();
                    var ws = wsPart.Worksheet;

                    ws.AppendChild(new AutoFilter {
                        Reference = "A2:B4"
                    });
                    ws.Save();
                })) {
                    edited.PreflightWorkbook();
                    edited.Save(savePath);
                }
            }

            using (var package = SpreadsheetDocument.Open(savePath, false)) {
                var wsPart = package.WorkbookPart!.WorksheetParts.First();
                Assert.Null(wsPart.Worksheet.Elements<AutoFilter>().FirstOrDefault());
                var tablePart = wsPart.TableDefinitionParts.Single();
                Assert.Equal("A1:B3", tablePart.Table!.AutoFilter!.Reference!.Value);
            }

            using (var reopened = ExcelDocument.Load(savePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(reopened.ValidateDocument());
            }

            File.Delete(path);
            File.Delete(savePath);
        }

        [Fact]
        public void Preflight_RemovesWorksheetAutoFilterWithoutRangeBeforeSave() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            string savePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");

            using (var doc = ExcelDocument.Create(path)) {
                var sheet = doc.AddSheet("Filters");

                using (ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(doc, package => {
                    var wsPart = package.WorkbookPart!.WorksheetParts.First();
                    var ws = wsPart.Worksheet;

                    var autoFilter = new AutoFilter();
                    var filterColumn = new FilterColumn { ColumnId = 0U };
                    filterColumn.Append(new Filters(new Filter { Val = "A" }));
                    autoFilter.Append(filterColumn);
                    ws.AppendChild(autoFilter);
                    ws.Save();
                })) {
                    edited.PreflightWorkbook();
                    edited.Save(savePath);
                }
            }

            using (var package = SpreadsheetDocument.Open(savePath, false)) {
                var wsPart = package.WorkbookPart!.WorksheetParts.First();
                Assert.Null(wsPart.Worksheet.Elements<AutoFilter>().FirstOrDefault());
            }

            using (var reopened = ExcelDocument.Load(savePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(reopened.ValidateDocument());
            }

            File.Delete(path);
            File.Delete(savePath);
        }

        [Fact]
        public void Preflight_NormalizesTableAutoFilterReferenceAndColumnsBeforeSave() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            string savePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");

            using (var doc = ExcelDocument.Create(path)) {
                var sheet = doc.AddSheet("Filters");
                sheet.Cell(1, 1).Value("Name");
                sheet.Cell(1, 2).Value("Value");
                sheet.Cell(2, 1).Value("A");
                sheet.Cell(2, 2).Value(1d);
                sheet.Cell(3, 1).Value("B");
                sheet.Cell(3, 2).Value(2d);
                sheet.AddTable("A1:B3", hasHeaderRow: true, name: "FilterTable", style: OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2, includeAutoFilter: true);

                using (ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(doc, package => {
                    var wsPart = package.WorkbookPart!.WorksheetParts.First();
                    var tablePart = wsPart.TableDefinitionParts.Single();
                    var autoFilter = tablePart.Table!.AutoFilter!;
                    autoFilter.Reference = "A1:A3";
                    autoFilter.RemoveAllChildren<FilterColumn>();
                    var keep = new FilterColumn { ColumnId = 0U };
                    keep.Append(new Filters(new Filter { Val = "A" }));
                    var duplicate = new FilterColumn { ColumnId = 0U };
                    duplicate.Append(new Filters(new Filter { Val = "B" }));
                    var outOfRange = new FilterColumn { ColumnId = 9U };
                    outOfRange.Append(new Filters(new Filter { Val = "C" }));
                    var empty = new FilterColumn { ColumnId = 1U };
                    autoFilter.Append(keep, duplicate, outOfRange, empty);
                    tablePart.Table.Save();
                })) {
                    edited.PreflightWorkbook();
                    edited.Save(savePath);
                }
            }

            using (var package = SpreadsheetDocument.Open(savePath, false)) {
                var wsPart = package.WorkbookPart!.WorksheetParts.First();
                var tablePart = wsPart.TableDefinitionParts.Single();
                var autoFilter = tablePart.Table!.AutoFilter!;
                Assert.Equal("A1:B3", autoFilter.Reference!.Value);
                var filterColumns = autoFilter.Elements<FilterColumn>().ToList();
                Assert.Single(filterColumns);
                Assert.Equal(0U, filterColumns[0].ColumnId!.Value);
            }

            using (var reopened = ExcelDocument.Load(savePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(reopened.ValidateDocument());
            }

            File.Delete(path);
            File.Delete(savePath);
        }

        [Fact]
        public void Preflight_RecreatesMissingWorksheetTablePartsBeforeSave() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            string savePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");

            using (var doc = ExcelDocument.Create(path)) {
                var sheet = doc.AddSheet("Tables");
                sheet.Cell(1, 1).Value("Name");
                sheet.Cell(1, 2).Value("Value");
                sheet.Cell(2, 1).Value("A");
                sheet.Cell(2, 2).Value(1d);
                sheet.Cell(3, 1).Value("B");
                sheet.Cell(3, 2).Value(2d);
                sheet.AddTable("A1:B3", hasHeaderRow: true, name: "RepairTable", style: OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2, includeAutoFilter: true);

                using (ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(doc, package => {
                    var wsPart = package.WorkbookPart!.WorksheetParts.First();
                    var tableParts = wsPart.Worksheet.Elements<TableParts>().FirstOrDefault();
                    Assert.NotNull(tableParts);
                    wsPart.Worksheet.RemoveChild(tableParts!);
                    wsPart.Worksheet.Save();
                })) {
                    edited.PreflightWorkbook();
                    edited.Save(savePath);
                }
            }

            using (var package = SpreadsheetDocument.Open(savePath, false)) {
                var wsPart = package.WorkbookPart!.WorksheetParts.First();
                var tableParts = wsPart.Worksheet.Elements<TableParts>().Single();
                Assert.Single(tableParts.Elements<TablePart>());
                Assert.Single(wsPart.TableDefinitionParts);
            }

            using (var reopened = ExcelDocument.Load(savePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(reopened.ValidateDocument());
            }

            File.Delete(path);
            File.Delete(savePath);
        }

        [Fact]
        public void Preflight_RemovesTableDefinitionWithInvalidRangeBeforeSave() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            string savePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");

            using (var doc = ExcelDocument.Create(path)) {
                var sheet = doc.AddSheet("Tables");
                sheet.Cell(1, 1).Value("Name");
                sheet.Cell(1, 2).Value("Value");
                sheet.Cell(2, 1).Value("A");
                sheet.Cell(2, 2).Value(1d);
                sheet.Cell(3, 1).Value("B");
                sheet.Cell(3, 2).Value(2d);
                sheet.AddTable("A1:B3", hasHeaderRow: true, name: "RepairTable", style: OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2, includeAutoFilter: true);

                using (ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(doc, package => {
                    var wsPart = package.WorkbookPart!.WorksheetParts.First();
                    var tablePart = wsPart.TableDefinitionParts.Single();
                    tablePart.Table!.Reference = "BadRange";
                    tablePart.Table.Save();
                })) {
                    edited.PreflightWorkbook();
                    edited.Save(savePath);
                }
            }

            using (var package = SpreadsheetDocument.Open(savePath, false)) {
                var wsPart = package.WorkbookPart!.WorksheetParts.First();
                Assert.Empty(wsPart.TableDefinitionParts);
                Assert.Null(wsPart.Worksheet.Elements<TableParts>().FirstOrDefault());
            }

            using (var reopened = ExcelDocument.Load(savePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(reopened.ValidateDocument());
            }

            File.Delete(path);
            File.Delete(savePath);
        }

        [Fact]
        public void Preflight_NormalizesMalformedTableColumnsBeforeSave() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            string savePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");

            using (var doc = ExcelDocument.Create(path)) {
                var sheet = doc.AddSheet("Tables");
                sheet.Cell(1, 1).Value("Name");
                sheet.Cell(1, 2).Value("Value");
                sheet.Cell(1, 3).Value("Note");
                sheet.Cell(2, 1).Value("A");
                sheet.Cell(2, 2).Value(1d);
                sheet.Cell(2, 3).Value("One");
                sheet.Cell(3, 1).Value("B");
                sheet.Cell(3, 2).Value(2d);
                sheet.Cell(3, 3).Value("Two");
                sheet.AddTable("A1:C3", hasHeaderRow: true, name: "RepairTable", style: OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2, includeAutoFilter: true);

                using (ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(doc, package => {
                    var wsPart = package.WorkbookPart!.WorksheetParts.First();
                    var tablePart = wsPart.TableDefinitionParts.Single();
                    tablePart.Table!.TableColumns = new TableColumns(
                        new TableColumn { Id = 0U, Name = string.Empty },
                        new TableColumn { Id = 1U, Name = "Name" },
                        new TableColumn { Id = 1U, Name = string.Empty }) {
                        Count = 3U
                    };
                    tablePart.Table.Save();
                })) {
                    edited.PreflightWorkbook();
                    edited.Save(savePath);
                }
            }

            using (var package = SpreadsheetDocument.Open(savePath, false)) {
                var wsPart = package.WorkbookPart!.WorksheetParts.First();
                var table = wsPart.TableDefinitionParts.Single().Table!;
                var columns = table.TableColumns!.Elements<TableColumn>().ToList();
                Assert.Equal(3U, table.TableColumns.Count!.Value);
                Assert.Equal(new uint[] { 1U, 2U, 3U }, columns.Select(column => column.Id!.Value).ToArray());
                Assert.All(columns, column => Assert.False(string.IsNullOrWhiteSpace(column.Name?.Value)));
                Assert.Equal(columns.Count, columns.Select(column => column.Name!.Value).Distinct(StringComparer.OrdinalIgnoreCase).Count());
            }

            using (var reopened = ExcelDocument.Load(savePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(reopened.ValidateDocument());
            }

            File.Delete(path);
            File.Delete(savePath);
        }

        [Fact]
        public void Preflight_RemovesProtectedRangesWithoutSheetProtectionBeforeSave() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            string savePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");

            using (var doc = ExcelDocument.Create(path)) {
                var sheet = doc.AddSheet("Protection");

                using (ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(doc, package => {
                    var wsPart = package.WorkbookPart!.WorksheetParts.First();
                    var ws = wsPart.Worksheet;

                    ws.AppendChild(new ProtectedRanges(
                        new ProtectedRange {
                            Name = "UnlockedBlock",
                            SequenceOfReferences = new ListValue<StringValue> { InnerText = "A1:B2" }
                        }));
                    ws.Save();
                })) {
                    edited.PreflightWorkbook();
                    edited.Save(savePath);
                }
            }

            using (var package = SpreadsheetDocument.Open(savePath, false)) {
                var wsPart = package.WorkbookPart!.WorksheetParts.First();
                Assert.Null(wsPart.Worksheet.Elements<SheetProtection>().FirstOrDefault());
                Assert.Null(wsPart.Worksheet.Elements<ProtectedRanges>().FirstOrDefault());
            }

            using (var reopened = ExcelDocument.Load(savePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(reopened.ValidateDocument());
            }

            File.Delete(path);
            File.Delete(savePath);
        }

        [Fact]
        public void Preflight_RemovesMalformedProtectedRangesBeforeSave() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            string savePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");

            using (var doc = ExcelDocument.Create(path)) {
                var sheet = doc.AddSheet("Protection");
                sheet.Protect();

                using (ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(doc, package => {
                    var wsPart = package.WorkbookPart!.WorksheetParts.First();
                    var ws = wsPart.Worksheet;

                    var protectedRanges = new ProtectedRanges(
                        new ProtectedRange {
                            Name = "ValidRange",
                            SequenceOfReferences = new ListValue<StringValue> { InnerText = "A1:B2" }
                        },
                        new ProtectedRange {
                            Name = "ValidRange",
                            SequenceOfReferences = new ListValue<StringValue> { InnerText = "C1:D2" }
                        },
                        new ProtectedRange {
                            Name = "MissingRef"
                        },
                        new ProtectedRange {
                            SequenceOfReferences = new ListValue<StringValue> { InnerText = "E1:F2" }
                        },
                        new ProtectedRange {
                            Name = "BadRef",
                            SequenceOfReferences = new ListValue<StringValue> { InnerText = "NotACell" }
                        });

                    var existingRanges = ws.Elements<ProtectedRanges>().FirstOrDefault();
                    if (existingRanges != null) {
                        ws.ReplaceChild(protectedRanges, existingRanges);
                    } else {
                        ws.AppendChild(protectedRanges);
                    }
                    ws.Save();
                })) {
                    edited.PreflightWorkbook();
                    edited.Save(savePath);
                }
            }

            using (var package = SpreadsheetDocument.Open(savePath, false)) {
                var wsPart = package.WorkbookPart!.WorksheetParts.First();
                var ranges = wsPart.Worksheet.Elements<ProtectedRanges>().Single();
                var keptRanges = ranges.Elements<ProtectedRange>().ToList();
                Assert.Single(keptRanges);
                Assert.Equal("ValidRange", keptRanges[0].Name!.Value);
                Assert.Equal("A1:B2", keptRanges[0].SequenceOfReferences!.InnerText);
            }

            using (var reopened = ExcelDocument.Load(savePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(reopened.ValidateDocument());
            }

            File.Delete(path);
            File.Delete(savePath);
        }

        [Fact]
        public void Preflight_NormalizesDuplicateSheetProtectionBeforeSave() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            string savePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");

            using (var doc = ExcelDocument.Create(path)) {
                var sheet = doc.AddSheet("Protection");

                using (ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(doc, package => {
                    var wsPart = package.WorkbookPart!.WorksheetParts.First();
                    var ws = wsPart.Worksheet;

                    ws.AppendChild(new SheetProtection {
                        Sheet = false,
                        AutoFilter = true
                    });
                    ws.AppendChild(new SheetProtection {
                        Sheet = true,
                        Sort = true
                    });
                    ws.Save();
                })) {
                    edited.PreflightWorkbook();
                    edited.Save(savePath);
                }
            }

            using (var package = SpreadsheetDocument.Open(savePath, false)) {
                var wsPart = package.WorkbookPart!.WorksheetParts.First();
                var protections = wsPart.Worksheet.Elements<SheetProtection>().ToList();
                Assert.Single(protections);
                Assert.True(protections[0].Sheet?.Value ?? false);
                Assert.True(protections[0].AutoFilter?.Value ?? false);
            }

            using (var reopened = ExcelDocument.Load(savePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(reopened.ValidateDocument());
            }

            File.Delete(path);
            File.Delete(savePath);
        }

        [Fact]
        public void Preflight_RemovesHyperlinkWithMissingRelationshipBeforeSave() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            string savePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");

            using (var doc = ExcelDocument.Create(path)) {
                var sheet = doc.AddSheet("Links");
                sheet.SetHyperlink(1, 1, "https://example.com", display: "Example");

                using (ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(doc, package => {
                    var wsPart = package.WorkbookPart!.WorksheetParts.First();
                    var hyperlink = wsPart.Worksheet.Elements<Hyperlinks>().Single().Elements<Hyperlink>().Single();
                    var relationship = wsPart.HyperlinkRelationships.Single();
                    wsPart.DeleteReferenceRelationship(relationship);
                    wsPart.Worksheet.Save();
                })) {
                    edited.PreflightWorkbook();
                    edited.Save(savePath);
                }
            }

            using (var package = SpreadsheetDocument.Open(savePath, false)) {
                var wsPart = package.WorkbookPart!.WorksheetParts.First();
                Assert.Null(wsPart.Worksheet.Elements<Hyperlinks>().FirstOrDefault());
                Assert.Empty(wsPart.HyperlinkRelationships);
            }

            using (var reopened = ExcelDocument.Load(savePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(reopened.ValidateDocument());
            }

            File.Delete(path);
            File.Delete(savePath);
        }

        [Fact]
        public void Preflight_RemovesUnreferencedHyperlinkRelationshipBeforeSave() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            string savePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");

            using (var doc = ExcelDocument.Create(path)) {
                var sheet = doc.AddSheet("Links");
                sheet.SetHyperlink(1, 1, "https://example.com/one", display: "One");

                using (ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(doc, package => {
                    var wsPart = package.WorkbookPart!.WorksheetParts.First();
                    wsPart.AddHyperlinkRelationship(new Uri("https://example.com/orphan"), true, "rId999");
                    wsPart.Worksheet.Save();
                })) {
                    edited.PreflightWorkbook();
                    edited.Save(savePath);
                }
            }

            using (var package = SpreadsheetDocument.Open(savePath, false)) {
                var wsPart = package.WorkbookPart!.WorksheetParts.First();
                Assert.Single(wsPart.Worksheet.Elements<Hyperlinks>().Single().Elements<Hyperlink>());
                Assert.Single(wsPart.HyperlinkRelationships);
                Assert.DoesNotContain(wsPart.HyperlinkRelationships, relationship => relationship.Id == "rId999");
            }

            using (var reopened = ExcelDocument.Load(savePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(reopened.ValidateDocument());
            }

            File.Delete(path);
            File.Delete(savePath);
        }

        [Fact]
        public void Preflight_NormalizesDuplicateHyperlinksForSingleReferenceBeforeSave() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            string savePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");

            using (var doc = ExcelDocument.Create(path)) {
                var sheet = doc.AddSheet("Links");
                sheet.SetHyperlink(1, 1, "https://example.com/one", display: "One");
                sheet.SetHyperlink(1, 2, "https://example.com/two", display: "Two");

                using (ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(doc, package => {
                    var wsPart = package.WorkbookPart!.WorksheetParts.First();
                    var hyperlinks = wsPart.Worksheet.Elements<Hyperlinks>().Single();
                    var a1 = hyperlinks.Elements<Hyperlink>().First(hyperlink => hyperlink.Reference!.Value == "A1");
                    var b1 = hyperlinks.Elements<Hyperlink>().First(hyperlink => hyperlink.Reference!.Value == "B1");
                    hyperlinks.InsertAfter((Hyperlink)b1.CloneNode(true), a1);
                    wsPart.Worksheet.Save();
                })) {
                    edited.PreflightWorkbook();
                    edited.Save(savePath);
                }
            }

            using (var package = SpreadsheetDocument.Open(savePath, false)) {
                var wsPart = package.WorkbookPart!.WorksheetParts.First();
                var hyperlinks = wsPart.Worksheet.Elements<Hyperlinks>().Single();
                var items = hyperlinks.Elements<Hyperlink>().ToList();
                Assert.Equal(2, items.Count);
                Assert.Single(items, hyperlink => hyperlink.Reference!.Value == "A1");
                Assert.Single(items, hyperlink => hyperlink.Reference!.Value == "B1");
                Assert.Equal(2, wsPart.HyperlinkRelationships.Count());
            }

            using (var reopened = ExcelDocument.Load(savePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(reopened.ValidateDocument());
            }

            File.Delete(path);
            File.Delete(savePath);
        }

        [Fact]
        public void Preflight_RemovesCalculationChainAndPreservesWorkbookCalculationPropertiesBeforeSave() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            string savePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");

            using (var doc = ExcelDocument.Create(path)) {
                var sheet = doc.AddSheet("Calc");
                sheet.Cell(1, 1).Value(1d);
                sheet.Cell(2, 1).Value(2d);
                sheet.Cell(3, 1).Formula("SUM(A1:A2)");

                using (ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(doc, package => {
                    var workbookPart = package.WorkbookPart!;
                    var chainPart = workbookPart.AddNewPart<CalculationChainPart>();
                    chainPart.CalculationChain = new CalculationChain();
                    chainPart.CalculationChain.InnerXml = "<x:c xmlns:x=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" r=\"A3\" i=\"999\" />";
                    workbookPart.Workbook.AppendChild(new CalculationProperties {
                        CalculationId = 1U,
                        ForceFullCalculation = false,
                        FullCalculationOnLoad = false
                    });
                    workbookPart.Workbook.Save();
                })) {
                    edited.PreflightWorkbook();
                    edited.Save(savePath);
                }
            }

            using (var package = SpreadsheetDocument.Open(savePath, false)) {
                var workbookPart = package.WorkbookPart!;
                Assert.Empty(workbookPart.GetPartsOfType<CalculationChainPart>());
                var calcProps = workbookPart.Workbook.Elements<CalculationProperties>().FirstOrDefault();
                Assert.NotNull(calcProps);
                Assert.Equal(1U, calcProps!.CalculationId!.Value);
                Assert.False(calcProps.ForceFullCalculation?.Value ?? false);
                Assert.False(calcProps.FullCalculationOnLoad?.Value ?? false);
            }

            using (var reopened = ExcelDocument.Load(savePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(reopened.ValidateDocument());
            }

            File.Delete(path);
            File.Delete(savePath);
        }

        [Fact]
        public void Preflight_RemovesCalculationChainWithoutFormulasBeforeSave() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            string savePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");

            using (var doc = ExcelDocument.Create(path)) {
                var sheet = doc.AddSheet("Calc");
                sheet.Cell(1, 1).Value("Value");

                using (ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(doc, package => {
                    var workbookPart = package.WorkbookPart!;
                    var chainPart = workbookPart.AddNewPart<CalculationChainPart>();
                    chainPart.CalculationChain = new CalculationChain();
                    chainPart.CalculationChain.InnerXml = "<x:c xmlns:x=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" r=\"A1\" i=\"1\" />";
                    workbookPart.Workbook.Save();
                })) {
                    edited.PreflightWorkbook();
                    edited.Save(savePath);
                }
            }

            using (var package = SpreadsheetDocument.Open(savePath, false)) {
                var workbookPart = package.WorkbookPart!;
                Assert.Empty(workbookPart.GetPartsOfType<CalculationChainPart>());
            }

            using (var reopened = ExcelDocument.Load(savePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(reopened.ValidateDocument());
            }

            File.Delete(path);
            File.Delete(savePath);
        }

        [Fact]
        public void Preflight_NormalizesStylesheetAndResetsInvalidStyleIndexesBeforeSave() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            string savePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");

            using (var doc = ExcelDocument.Create(path)) {
                var sheet = doc.AddSheet("Styles");
                sheet.Cell(1, 1).Value("Value");

                using (ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(doc, package => {
                    var workbookPart = package.WorkbookPart!;
                    var stylesPart = workbookPart.WorkbookStylesPart ?? workbookPart.AddNewPart<WorkbookStylesPart>();
                    stylesPart.Stylesheet = new Stylesheet(
                        new Fonts(new Font()) { Count = 9U },
                        new Fills(new Fill(new PatternFill { PatternType = PatternValues.None })) { Count = 1U },
                        new Borders(new Border()) { Count = 7U },
                        new CellStyleFormats(new CellFormat()) { Count = 4U },
                        new CellFormats(
                            new CellFormat {
                                FontId = 8U,
                                FillId = 5U,
                                BorderId = 4U,
                                FormatId = 3U
                            }) { Count = 1U });
                    stylesPart.Stylesheet.Save();
                })) {
                    var cell = Assert.Single(ExcelWorksheetScan.Cells(edited.Sheets[0].GetWorksheetGridIncludingPendingCells()));
                    cell.StyleIndex = 42U;
                    edited.PreflightWorkbook();
                    edited.Save(savePath);
                }
            }

            using (var package = SpreadsheetDocument.Open(savePath, false)) {
                var workbookPart = package.WorkbookPart!;
                var stylesheet = workbookPart.WorkbookStylesPart!.Stylesheet!;
                Assert.Equal(1U, stylesheet.Fonts!.Count!.Value);
                Assert.Equal(2U, stylesheet.Fills!.Count!.Value);
                Assert.Equal(1U, stylesheet.Borders!.Count!.Value);
                Assert.Equal(1U, stylesheet.CellStyleFormats!.Count!.Value);
                Assert.Equal(1U, stylesheet.CellFormats!.Count!.Value);

                var baseFormat = stylesheet.CellFormats.Elements<CellFormat>().Single();
                Assert.Equal(0U, baseFormat.FontId!.Value);
                Assert.Equal(0U, baseFormat.FillId!.Value);
                Assert.Equal(0U, baseFormat.BorderId!.Value);
                Assert.Equal(0U, baseFormat.FormatId!.Value);

                var cell = workbookPart.WorksheetParts.First().Worksheet.Descendants<Cell>().Single();
                Assert.Equal(0U, cell.StyleIndex!.Value);
            }

            using (var reopened = ExcelDocument.Load(savePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(reopened.ValidateDocument());
            }

            File.Delete(path);
            File.Delete(savePath);
        }

        [Fact]
        public void Preflight_RepairsSharedStringTableMetadataAndMissingIndexesBeforeSave() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            string savePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");

            using (var doc = ExcelDocument.Create(path)) {
                var sheet = doc.AddSheet("Strings");
                sheet.Cell(1, 1).Value("Alpha");
                sheet.Cell(2, 1).Value("Beta");

                using (ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(doc, package => {
                    var workbookPart = package.WorkbookPart!;
                    var sharedStringTable = workbookPart.SharedStringTablePart!.SharedStringTable!;
                    sharedStringTable.RemoveChild(sharedStringTable.Elements<SharedStringItem>().Last());
                    sharedStringTable.Count = 99U;
                    sharedStringTable.UniqueCount = 1U;
                    sharedStringTable.Save();
                })) {
                    edited.PreflightWorkbook();
                    edited.Save(savePath);
                }
            }

            using (var package = SpreadsheetDocument.Open(savePath, false)) {
                var workbookPart = package.WorkbookPart!;
                var sharedStringTable = workbookPart.SharedStringTablePart!.SharedStringTable!;
                var items = sharedStringTable.Elements<SharedStringItem>().ToList();
                Assert.Equal(2, items.Count);
                Assert.Equal("Alpha", items[0].InnerText);
                Assert.Equal(string.Empty, items[1].InnerText);
                Assert.Equal(2U, sharedStringTable.Count!.Value);
                Assert.Equal(2U, sharedStringTable.UniqueCount!.Value);
            }

            using (var reopened = ExcelDocument.Load(savePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(reopened.ValidateDocument());
            }

            File.Delete(path);
            File.Delete(savePath);
        }

        [Fact]
        public void Preflight_RecountsSharedStringItemsAfterDirectMutationBeforeSave() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            string savePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");

            using (var doc = ExcelDocument.Create(path)) {
                var sheet = doc.AddSheet("Strings");
                sheet.Cell(1, 1).Value("Alpha");
                sheet.Cell(2, 1).Value("Beta");

                using (ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(doc, package => {
                    var workbookPart = package.WorkbookPart!;
                    var sharedStringTable = workbookPart.SharedStringTablePart!.SharedStringTable!;
                    sharedStringTable.RemoveChild(sharedStringTable.Elements<SharedStringItem>().Last());
                    sharedStringTable.Count = 2U;
                    sharedStringTable.UniqueCount = 2U;
                    sharedStringTable.Save();
                })) {
                    edited.PreflightWorkbook();
                    edited.Save(savePath);
                }
            }

            using (var package = SpreadsheetDocument.Open(savePath, false)) {
                var sharedStringTable = package.WorkbookPart!.SharedStringTablePart!.SharedStringTable!;
                var items = sharedStringTable.Elements<SharedStringItem>().ToList();
                Assert.Equal(2, items.Count);
                Assert.Equal("Alpha", items[0].InnerText);
                Assert.Equal(string.Empty, items[1].InnerText);
                Assert.Equal(2U, sharedStringTable.Count!.Value);
                Assert.Equal(2U, sharedStringTable.UniqueCount!.Value);
            }

            using (var reopened = ExcelDocument.Load(savePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(reopened.ValidateDocument());
            }

            File.Delete(path);
            File.Delete(savePath);
        }

        [Fact]
        public void Preflight_ConvertsMalformedSharedStringCellToInlineStringBeforeSave() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            string savePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");

            using (var doc = ExcelDocument.Create(path)) {
                var sheet = doc.AddSheet("Strings");
                sheet.Cell(1, 1).Value("Alpha");
                doc.Save(path);
            }

            using (var package = SpreadsheetDocument.Open(path, true)) {
                var wsPart = package.WorkbookPart!.WorksheetParts.First();
                var cell = wsPart.Worksheet.Descendants<Cell>().Single();
                cell.DataType = CellValues.SharedString;
                cell.RemoveAllChildren<CellValue>();
                cell.RemoveAllChildren<InlineString>();
                cell.AppendChild(new CellValue("NotAnIndex"));
                wsPart.Worksheet.Save();
            }

            using (var doc = ExcelDocument.Load(path)) {
                doc.Save(savePath, new ExcelSaveOptions { FastPackageWriter = false, SafePreflight = true });
            }

            using (var package = SpreadsheetDocument.Open(savePath, false)) {
                var cell = package.WorkbookPart!.WorksheetParts.First().Worksheet.Descendants<Cell>().Single();
                Assert.Equal("inlineStr", cell.DataType!.InnerText);
                Assert.Null(cell.CellValue);
                Assert.Equal("NotAnIndex", cell.InlineString!.InnerText);
            }

            using (var reopened = ExcelDocument.Load(savePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(reopened.ValidateDocument());
            }

            File.Delete(path);
            File.Delete(savePath);
        }

        [Fact]
        public void Preflight_DoesNotAllocateAnUnboundedSharedStringRepairGap() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            string savePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");

            using (var doc = ExcelDocument.Create(path)) {
                doc.AddSheet("Strings").Cell(1, 1).Value("Alpha");
                doc.Save(path);
            }

            using (var package = SpreadsheetDocument.Open(path, true)) {
                var worksheetPart = package.WorkbookPart!.WorksheetParts.First();
                var cell = worksheetPart.Worksheet.Descendants<Cell>().Single();
                cell.DataType = CellValues.SharedString;
                cell.RemoveAllChildren<CellValue>();
                cell.RemoveAllChildren<InlineString>();
                cell.AppendChild(new CellValue("2000000"));
                worksheetPart.Worksheet.Save();
            }

            using (var doc = ExcelDocument.Load(path)) {
                doc.Save(savePath, new ExcelSaveOptions { FastPackageWriter = false, SafePreflight = true });
            }

            using (var package = SpreadsheetDocument.Open(savePath, false)) {
                var sharedStrings = package.WorkbookPart!.SharedStringTablePart!.SharedStringTable!;
                Assert.Single(sharedStrings.Elements<SharedStringItem>());

                var cell = package.WorkbookPart.WorksheetParts.First().Worksheet.Descendants<Cell>().Single();
                Assert.Equal("inlineStr", cell.DataType!.InnerText);
                Assert.Equal("2000000", cell.InlineString!.InnerText);
            }

            File.Delete(path);
            File.Delete(savePath);
        }

        [Fact]
        public void Preflight_CreatesWorkbookViewAndNormalizesSheetViewReferenceBeforeSave() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            string savePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");

            using (var doc = ExcelDocument.Create(path)) {
                var sheet = doc.AddSheet("View");
                sheet.View.ShowGridlines = false;

                using (ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(doc, package => {
                    var workbook = package.WorkbookPart!.Workbook;
                    var workbookViews = workbook.GetFirstChild<BookViews>();
                    if (workbookViews != null) {
                        workbook.RemoveChild(workbookViews);
                    }

                    var wsPart = package.WorkbookPart!.WorksheetParts.First();
                    var sheetView = wsPart.Worksheet.GetFirstChild<SheetViews>()!.GetFirstChild<SheetView>()!;
                    sheetView.WorkbookViewId = 8U;
                    wsPart.Worksheet.Save();
                    workbook.Save();
                })) {
                    edited.PreflightWorkbook();
                    edited.Save(savePath);
                }
            }

            using (var package = SpreadsheetDocument.Open(savePath, false)) {
                var workbook = package.WorkbookPart!.Workbook;
                var workbookViews = workbook.GetFirstChild<BookViews>();
                Assert.NotNull(workbookViews);
                Assert.Single(workbookViews!.Elements<WorkbookView>());

                var sheetView = package.WorkbookPart.WorksheetParts.First().Worksheet.GetFirstChild<SheetViews>()!.GetFirstChild<SheetView>()!;
                Assert.Equal(0U, sheetView.WorkbookViewId!.Value);
            }

            using (var reopened = ExcelDocument.Load(savePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(reopened.ValidateDocument());
            }

            File.Delete(path);
            File.Delete(savePath);
        }

        [Fact]
        public void Preflight_RemovesPaneSelectionsWhenPaneIsMissingBeforeSave() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            string savePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");

            using (var doc = ExcelDocument.Create(path)) {
                var sheet = doc.AddSheet("View");
                sheet.View.ShowGridlines = false;

                using (ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(doc, package => {
                    var wsPart = package.WorkbookPart!.WorksheetParts.First();
                    var sheetView = wsPart.Worksheet.GetFirstChild<SheetViews>()!.GetFirstChild<SheetView>()!;
                    sheetView.Append(new Selection {
                        Pane = PaneValues.TopRight,
                        ActiveCell = "B1",
                        SequenceOfReferences = new ListValue<StringValue> { InnerText = "B1" }
                    });
                    sheetView.Append(new Selection {
                        ActiveCell = "A1",
                        SequenceOfReferences = new ListValue<StringValue> { InnerText = "A1" }
                    });
                    wsPart.Worksheet.Save();
                })) {
                    edited.PreflightWorkbook();
                    edited.Save(savePath);
                }
            }

            using (var package = SpreadsheetDocument.Open(savePath, false)) {
                var sheetView = package.WorkbookPart!.WorksheetParts.First().Worksheet.GetFirstChild<SheetViews>()!.GetFirstChild<SheetView>()!;
                Assert.Null(sheetView.GetFirstChild<Pane>());

                var selections = sheetView.Elements<Selection>().ToList();
                Assert.Single(selections);
                Assert.Null(selections[0].Pane);
                Assert.Equal("A1", selections[0].ActiveCell!.Value);
                Assert.Equal("A1", selections[0].SequenceOfReferences!.InnerText);
            }

            using (var reopened = ExcelDocument.Load(savePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(reopened.ValidateDocument());
            }

            File.Delete(path);
            File.Delete(savePath);
        }

        [Fact]
        public void Preflight_NormalizesFrozenPaneSelectionsBeforeSave() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            string savePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");

            using (var doc = ExcelDocument.Create(path)) {
                var sheet = doc.AddSheet("Freeze");
                sheet.View.Freeze(topRows: 1, leftColumns: 1);

                using (ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(doc, package => {
                    var wsPart = package.WorkbookPart!.WorksheetParts.First();
                    var sheetView = wsPart.Worksheet.GetFirstChild<SheetViews>()!.GetFirstChild<SheetView>()!;
                    var pane = sheetView.GetFirstChild<Pane>()!;
                    pane.TopLeftCell = "NotACell";
                    pane.ActivePane = PaneValues.TopLeft;

                    sheetView.Append(new Selection {
                        Pane = PaneValues.BottomRight,
                        ActiveCell = "Bogus",
                        SequenceOfReferences = new ListValue<StringValue> { InnerText = "Bogus" }
                    });
                    wsPart.Worksheet.Save();
                })) {
                    edited.PreflightWorkbook();
                    edited.Save(savePath);
                }
            }

            using (var package = SpreadsheetDocument.Open(savePath, false)) {
                var sheetView = package.WorkbookPart!.WorksheetParts.First().Worksheet.GetFirstChild<SheetViews>()!.GetFirstChild<SheetView>()!;
                var pane = sheetView.GetFirstChild<Pane>();
                Assert.NotNull(pane);
                Assert.Equal("B2", pane!.TopLeftCell!.Value);
                Assert.Equal(PaneValues.BottomRight, pane.ActivePane!.Value);

                var selections = sheetView.Elements<Selection>().ToList();
                Assert.Equal(4, selections.Count);
                Assert.Single(selections, selection => selection.Pane == null);
                Assert.Single(selections, selection => selection.Pane?.Value == PaneValues.TopRight);
                Assert.Single(selections, selection => selection.Pane?.Value == PaneValues.BottomLeft);
                Assert.Single(selections, selection => selection.Pane?.Value == PaneValues.BottomRight);
                Assert.All(selections.Where(selection => selection.Pane != null), selection => {
                    Assert.Equal("B2", selection.ActiveCell!.Value);
                    Assert.Equal("B2", selection.SequenceOfReferences!.InnerText);
                });
            }

            using (var reopened = ExcelDocument.Load(savePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(reopened.ValidateDocument());
            }

            File.Delete(path);
            File.Delete(savePath);
        }

        [Fact]
        public void RepairWorkbook_NormalizesPageBreakContainersBeforeSave() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            string savePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");

            using (var doc = ExcelDocument.Create(path)) {
                var sheet = doc.AddSheet("Print");
                sheet.Cell(1, 1).Value("Value");

                using (ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(doc, package => {
                    var wsPart = package.WorkbookPart!.WorksheetParts.First();
                    var ws = wsPart.Worksheet;

                    ws.Append(new RowBreaks(
                        new Break { Id = 5U, Min = 99U, Max = 1U },
                        new Break { Id = 5U, Min = 0U, Max = 3U },
                        new Break()) {
                        Count = 99U,
                        ManualBreakCount = 44U
                    });

                    ws.Append(new ColumnBreaks(
                        new Break { Id = 2U, Min = 10U, Max = 1U },
                        new Break { Id = 2U, Min = 0U, Max = 4U },
                        new Break()) {
                        Count = 88U,
                        ManualBreakCount = 33U
                    });
                    ws.Save();
                })) {
                    edited.RepairWorkbook(new ExcelWorkbookRepairOptions { Save = false });
                    edited.Save(savePath);
                }
            }

            using (var package = SpreadsheetDocument.Open(savePath, false)) {
                var ws = package.WorkbookPart!.WorksheetParts.First().Worksheet;

                var rowBreaks = ws.GetFirstChild<RowBreaks>();
                Assert.NotNull(rowBreaks);
                var rowBreak = Assert.Single(rowBreaks!.Elements<Break>());
                Assert.Equal(5U, rowBreak.Id!.Value);
                Assert.Equal(0U, rowBreak.Min!.Value);
                Assert.Equal(16383U, rowBreak.Max!.Value);
                Assert.True(rowBreak.ManualPageBreak!.Value);
                Assert.Equal(1U, rowBreaks.Count!.Value);
                Assert.Equal(1U, rowBreaks.ManualBreakCount!.Value);

                var columnBreaks = ws.GetFirstChild<ColumnBreaks>();
                Assert.NotNull(columnBreaks);
                var columnBreak = Assert.Single(columnBreaks!.Elements<Break>());
                Assert.Equal(2U, columnBreak.Id!.Value);
                Assert.Equal(0U, columnBreak.Min!.Value);
                Assert.Equal(1048575U, columnBreak.Max!.Value);
                Assert.True(columnBreak.ManualPageBreak!.Value);
                Assert.Equal(1U, columnBreaks.Count!.Value);
                Assert.Equal(1U, columnBreaks.ManualBreakCount!.Value);
            }

            using (var reopened = ExcelDocument.Load(savePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(reopened.ValidateDocument());
            }

            File.Delete(path);
            File.Delete(savePath);
        }

        [Fact]
        public void ManualPageBreaks_CanBeRemovedAndCleared() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using (var doc = ExcelDocument.Create(path)) {
                var original = doc.AddSheet("Print");
                original.Cell(1, 1).Value("Value");

                Assert.Throws<ArgumentOutOfRangeException>(() => original.AddManualRowPageBreak(ExcelA1.MaxRows + 1, save: false));
                Assert.Throws<ArgumentOutOfRangeException>(() => original.AddManualColumnPageBreak(ExcelA1.MaxColumns + 1, save: false));

                original.AddManualRowPageBreak(3, save: false);
                original.AddManualRowPageBreak(6, save: false);
                original.AddManualColumnPageBreak(2, save: false);
                original.AddManualColumnPageBreak(4, save: false);

                using ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(doc, package => {
                    RowBreaks automaticBreaks = package.WorkbookPart!.WorksheetParts.First().Worksheet.GetFirstChild<RowBreaks>()!;
                    automaticBreaks.Append(new Break { Id = 9U, Min = 0U, Max = 16383U, ManualPageBreak = false });
                    automaticBreaks.Count = 3U;
                    automaticBreaks.ManualBreakCount = 2U;
                });
                var sheet = edited.Sheets[0];

                Assert.Equal(new[] { 3, 6 }, sheet.GetManualRowPageBreaks());
                Assert.Equal(new[] { 2, 4 }, sheet.GetManualColumnPageBreaks());
                Assert.False(sheet.RemoveManualRowPageBreak(9, save: false));
                Assert.Contains(ReadWorksheetMarkup(sheet).GetFirstChild<RowBreaks>()!.Elements<Break>(), pageBreak => pageBreak.Id?.Value == 9U && pageBreak.ManualPageBreak?.Value != true);

                Assert.True(sheet.RemoveManualRowPageBreak(3, save: false));
                Assert.False(sheet.RemoveManualRowPageBreak(99, save: false));
                Assert.Equal(new[] { 6 }, sheet.GetManualRowPageBreaks());

                Assert.True(sheet.ClearManualColumnPageBreaks(save: false));
                Assert.False(sheet.ClearManualColumnPageBreaks(save: false));
                Assert.Empty(sheet.GetManualColumnPageBreaks());

                Assert.True(sheet.ClearManualPageBreaks(save: false));
                Assert.False(sheet.ClearManualPageBreaks(save: false));
                Assert.Empty(sheet.GetManualRowPageBreaks());
                Assert.Contains(ReadWorksheetMarkup(sheet).GetFirstChild<RowBreaks>()!.Elements<Break>(), pageBreak => pageBreak.Id?.Value == 9U && pageBreak.ManualPageBreak?.Value != true);
            }

            File.Delete(path);
        }

        [Fact]
        public void ManualPageBreaks_ClearOnlyManualBreaks() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using (var doc = ExcelDocument.Create(path)) {
                var sheet = doc.AddSheet("Print");
                sheet.Cell(1, 1).Value("Value");
                sheet.AddManualRowPageBreak(3, save: false);

                using ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(doc, package => {
                    RowBreaks rowBreaks = package.WorkbookPart!.WorksheetParts.First().Worksheet.GetFirstChild<RowBreaks>()!;
                    rowBreaks.Append(new Break {
                        Id = 10U,
                        Min = 0U,
                        Max = 16383U,
                        ManualPageBreak = false
                    });
                    rowBreaks.Count = 2U;
                    rowBreaks.ManualBreakCount = 1U;
                });

                Assert.True(edited.Sheets[0].ClearManualRowPageBreaks(save: false));
                RowBreaks remaining = ReadWorksheetMarkup(edited.Sheets[0]).GetFirstChild<RowBreaks>()!;
                Break automatic = Assert.Single(remaining.Elements<Break>());
                Assert.Equal(10U, automatic.Id!.Value);
                Assert.False(automatic.ManualPageBreak!.Value);
                Assert.Equal(1U, remaining.Count!.Value);
                Assert.Equal(0U, remaining.ManualBreakCount!.Value);
            }

            File.Delete(path);
        }

        [Fact]
        public void Preflight_NormalizesPrintMarginsAndScaleBeforeSave() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            string savePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");

            using (var doc = ExcelDocument.Create(path)) {
                var sheet = doc.AddSheet("Print");
                sheet.Cell(1, 1).Value("Value");

                using (ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(doc, package => {
                    var wsPart = package.WorkbookPart!.WorksheetParts.First();
                    var ws = wsPart.Worksheet;

                    ws.Append(new PrintOptions());
                    ws.Append(new PageMargins {
                        Left = -1D,
                        Right = -5D,
                        Top = -2D,
                        Bottom = -3D,
                        Header = -4D,
                        Footer = -6D
                    });
                    ws.Append(new PageSetup {
                        Scale = 500U
                    });
                    ws.Save();
                })) {
                    edited.PreflightWorkbook();
                    edited.Save(savePath);
                }
            }

            using (var package = SpreadsheetDocument.Open(savePath, false)) {
                var ws = package.WorkbookPart!.WorksheetParts.First().Worksheet;
                Assert.Null(ws.GetFirstChild<PrintOptions>());

                var pageMargins = ws.GetFirstChild<PageMargins>();
                Assert.NotNull(pageMargins);
                Assert.Equal(0.7D, pageMargins!.Left!.Value);
                Assert.Equal(0.7D, pageMargins.Right!.Value);
                Assert.Equal(0.75D, pageMargins.Top!.Value);
                Assert.Equal(0.75D, pageMargins.Bottom!.Value);
                Assert.Equal(0.3D, pageMargins.Header!.Value);
                Assert.Equal(0.3D, pageMargins.Footer!.Value);

                var pageSetup = ws.GetFirstChild<PageSetup>();
                Assert.NotNull(pageSetup);
                Assert.Equal(100U, pageSetup!.Scale!.Value);
            }

            using (var reopened = ExcelDocument.Load(savePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(reopened.ValidateDocument());
            }

            File.Delete(path);
            File.Delete(savePath);
        }

        [Fact]
        public void Save_RemovesDuplicateSheetDimensionAndRebuildsReferenceBeforeSave() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            string savePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");

            using (var doc = ExcelDocument.Create(path)) {
                var sheet = doc.AddSheet("Dimension");
                sheet.Cell(2, 2).Value("Value");
                sheet.Cell(4, 3).Value("Other");

                // Edit the open worksheet's own markup: the save repairs a sheet the workbook is editing.
                const int spreadsheet = OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.SpreadsheetML;
                var ws = sheet.WorksheetMetadataRoot;
                var firstDimension = ws.Child(spreadsheet, "dimension");
                if (firstDimension.IsNone) {
                    firstDimension = ExcelSheet.InsertWorksheetElement(ws, "dimension");
                }
                firstDimension.SetAttribute("ref", "Z99:Z100");
                firstDimension.InsertAfterSelf(ws.CreateElement(spreadsheet, "dimension")).SetAttribute("ref", "BadRef");

                doc.Save(savePath);
            }

            using (var package = SpreadsheetDocument.Open(savePath, false)) {
                var ws = package.WorkbookPart!.WorksheetParts.First().Worksheet;
                var dimensions = ws.Elements<SheetDimension>().ToList();
                Assert.Single(dimensions);
                Assert.Equal("B2:C4", dimensions[0].Reference!.Value);
            }

            using (var reopened = ExcelDocument.Load(savePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(reopened.ValidateDocument());
            }

            File.Delete(path);
            File.Delete(savePath);
        }

        [Fact]
        public void Save_ComputesSheetDimensionFromRowsAndCellsWithoutReferences() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            string savePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");

            using (var doc = ExcelDocument.Create(path)) {
                var sheet = doc.AddSheet("Dimension");

                // Edit the open worksheet's own cell grid: one row whose cells carry no references.
                var sheetData = sheet.GetOrCreateSheetData();
                var row = sheetData.AppendRow();
                row.RowIndex = 3U;
                row.Append(new ExcelGridCell { ValueType = ExcelCellValueType.String, ValueText = "Alpha" });
                row.Append(new ExcelGridCell { ValueType = ExcelCellValueType.String, ValueText = "Beta" });

                doc.Save(savePath);
            }

            using (var package = SpreadsheetDocument.Open(savePath, false)) {
                var ws = package.WorkbookPart!.WorksheetParts.First().Worksheet;
                var dimension = ws.GetFirstChild<SheetDimension>();
                Assert.NotNull(dimension);
                Assert.Equal("A3:B3", dimension!.Reference!.Value);
            }

            using (var reopened = ExcelDocument.Load(savePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(reopened.ValidateDocument());
            }

            using (var reopenedForRead = ExcelDocument.Load(savePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Equal("A3:B3", reopenedForRead.Sheets.First().UsedRange.Address);
            }

            File.Delete(path);
            File.Delete(savePath);
        }
    }
}

