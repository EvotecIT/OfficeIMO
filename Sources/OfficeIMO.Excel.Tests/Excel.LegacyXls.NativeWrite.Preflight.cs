using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using OfficeIMO.Excel.LegacyXls;
using OfficeIMO.Excel.LegacyXls.Model;
using System.Globalization;
using System.Reflection;
using System.Text;
using System.Xml.Linq;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void LegacyXls_NativeSave_WritesProtectedRanges() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument source = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = source.AddSheet("Protected");
                    sheet.Cell(1, 1).Value("Protected range");
                    sheet.Cell(2, 3).Value("Second range");
                    sheet.Protect();

                    using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(source, package => {
                        WorksheetPart worksheetPart = PreflightPackageEdits.Worksheet(package, "Protected");
                        worksheetPart.Worksheet.AppendChild(new ProtectedRanges(
                            new ProtectedRange {
                                Name = "UnlockedBlock",
                                Password = "BEEF",
                                SequenceOfReferences = new ListValue<StringValue> { InnerText = "A1:A1 C2:D2" }
                            }));
                        worksheetPart.Worksheet.Save();
                    });

                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                Assert.False(result.HasImportErrors, FormatUnsupportedFeatures(result.UnsupportedFeatures));
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                LegacyXlsWorksheet worksheet = Assert.Single(result.Workbook.Worksheets);
                LegacyXlsProtectedRange protectedRange = Assert.Single(worksheet.ProtectedRanges);
                Assert.Equal("UnlockedBlock", protectedRange.Name);
                Assert.Equal("BEEF", protectedRange.LegacyPasswordHash);
                Assert.Equal(new[] { "A1", "C2:D2" }, protectedRange.References);
                AssertBiffRecordOccursBefore(xlsOutputPath, 0x0867, 0x0868);

                using SdkPackageSnapshot projected = SdkPackageSnapshot.Open(result.Document);
                ProtectedRange projectedRange = Assert.Single(
                    projected.Worksheet(result.Document.Sheets.Single().Name).Worksheet
                        .Elements<ProtectedRanges>()
                        .Single()
                        .Elements<ProtectedRange>());
                Assert.Equal("UnlockedBlock", projectedRange.Name!.Value);
                Assert.Equal("BEEF", projectedRange.Password!.Value);
                Assert.Equal("A1 C2:D2", projectedRange.SequenceOfReferences!.InnerText);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_TreatsSingleCellProtectedRangeReferencesAsOneCellRanges() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument source = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = source.AddSheet("SingleProtected");
                    sheet.Cell(1, 1).Value("Editable");
                    sheet.Protect();

                    using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(source, package => {
                        WorksheetPart worksheetPart = PreflightPackageEdits.Worksheet(package, "SingleProtected");
                        worksheetPart.Worksheet.AppendChild(new ProtectedRanges(
                            new ProtectedRange {
                                Name = "OneCell",
                                SequenceOfReferences = new ListValue<StringValue> { InnerText = "A1" }
                            }));
                        worksheetPart.Worksheet.Save();
                    });

                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                LegacyXlsWorksheet worksheet = Assert.Single(result.Workbook.Worksheets);
                LegacyXlsProtectedRange protectedRange = Assert.Single(worksheet.ProtectedRanges);
                Assert.Equal("A1", Assert.Single(protectedRange.References));
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksOversizedProtectedRangePayloadsBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("protected range payload lengths outside BIFF8 limits", (document, sheet) => {
                sheet.Cell(1, 1).Value("Protected range");
                sheet.Protect();
            }, (package, worksheetPart) => {
                worksheetPart.Worksheet.AppendChild(new ProtectedRanges(
                    new ProtectedRange {
                        Name = new string('P', 9000),
                        SequenceOfReferences = new ListValue<StringValue> { InnerText = "A1:A1" }
                    }));
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksProtectedRangeUnsupportedAttributesBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("protected ranges with unsupported metadata", (document, sheet) => {
                sheet.Cell(1, 1).Value("Protected range metadata");
                sheet.Protect();
            }, (package, worksheetPart) => {
                var protectedRange = new ProtectedRange {
                    Name = "UnlockedBlock",
                    SequenceOfReferences = new ListValue<StringValue> { InnerText = "A1:A1" }
                };
                protectedRange.SetAttribute(new OpenXmlAttribute("customMetadata", string.Empty, "present"));
                worksheetPart.Worksheet.AppendChild(new ProtectedRanges(protectedRange));
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksProtectedRangeUnsupportedCollectionMetadataBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("protected ranges with unsupported metadata", (document, sheet) => {
                sheet.Cell(1, 1).Value("Protected range collection metadata");
                sheet.Protect();
            }, (package, worksheetPart) => {
                var protectedRanges = new ProtectedRanges(
                    new ProtectedRange {
                        Name = "UnlockedBlock",
                        SequenceOfReferences = new ListValue<StringValue> { InnerText = "A1:A1" }
                    });
                protectedRanges.SetAttribute(new OpenXmlAttribute("customMetadata", string.Empty, "present"));
                worksheetPart.Worksheet.AppendChild(protectedRanges);
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksModernWorkbookProtectionHashesBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("modern workbook protection hashes", (document, sheet) => {
                sheet.Cell(1, 1).Value("Modern workbook hash");
                document.ProtectWorkbook(new ExcelWorkbookProtectionOptions {
                    ProtectStructure = true,
                    LegacyPasswordHash = "CAFE"
                });
            }, (package, worksheetPart) => {
                WorkbookProtection protection = package.WorkbookPart!.Workbook.GetFirstChild<WorkbookProtection>()!;
                protection.SetAttribute(new OpenXmlAttribute("workbookAlgorithmName", string.Empty, "SHA-512"));
                protection.SetAttribute(new OpenXmlAttribute("workbookHashValue", string.Empty, Convert.ToBase64String(new byte[] { 1, 2, 3, 4 })));
                package.WorkbookPart!.Workbook.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksModernWorkbookRevisionProtectionHashesBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("workbook revision protection", (document, sheet) => {
                sheet.Cell(1, 1).Value("Revision protection");
                document.ProtectWorkbook(new ExcelWorkbookProtectionOptions {
                    ProtectStructure = true,
                    LegacyPasswordHash = "CAFE"
                });
            }, (package, worksheetPart) => {
                WorkbookProtection protection = package.WorkbookPart!.Workbook.GetFirstChild<WorkbookProtection>()!;
                protection.LockRevision = true;
                protection.RevisionsPassword = "BEEF";
                protection.SetAttribute(new OpenXmlAttribute("revisionsAlgorithmName", string.Empty, "SHA-512"));
                protection.SetAttribute(new OpenXmlAttribute("revisionsHashValue", string.Empty, Convert.ToBase64String(new byte[] { 9, 8, 7, 6 })));
                package.WorkbookPart!.Workbook.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksModernWorksheetProtectionHashesBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("modern worksheet protection hashes", (document, sheet) => {
                sheet.Cell(1, 1).Value("Modern worksheet hash");
                sheet.Protect(new ExcelSheetProtectionOptions {
                    LegacyPasswordHash = "BEEF"
                });
            }, (package, worksheetPart) => {
                SheetProtection protection = worksheetPart.Worksheet.Elements<SheetProtection>().Single();
                protection.SetAttribute(new OpenXmlAttribute("algorithmName", string.Empty, "SHA-512"));
                protection.SetAttribute(new OpenXmlAttribute("hashValue", string.Empty, Convert.ToBase64String(new byte[] { 5, 6, 7, 8 })));
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksInvalidWorkbookProtectionHashesBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("invalid workbook protection password hashes", (document, sheet) => {
                sheet.Cell(1, 1).Value("Invalid workbook hash");
                document.ProtectWorkbook(new ExcelWorkbookProtectionOptions {
                    ProtectStructure = true,
                    LegacyPasswordHash = "CAFE"
                });
            }, (package, worksheetPart) => {
                WorkbookProtection protection = package.WorkbookPart!.Workbook.GetFirstChild<WorkbookProtection>()!;
                protection.SetAttribute(new OpenXmlAttribute("workbookPassword", string.Empty, "10000"));
                package.WorkbookPart!.Workbook.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksInvalidWorksheetProtectionHashesBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("invalid worksheet protection password hashes", (document, sheet) => {
                sheet.Cell(1, 1).Value("Invalid worksheet hash");
                sheet.Protect(new ExcelSheetProtectionOptions {
                    LegacyPasswordHash = "BEEF"
                });
            }, (package, worksheetPart) => {
                SheetProtection protection = worksheetPart.Worksheet.Elements<SheetProtection>().Single();
                protection.SetAttribute(new OpenXmlAttribute("password", string.Empty, "10000"));
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksInvalidWriteReservationHashesBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("invalid write-reservation password hashes", (document, sheet) => {
                sheet.Cell(1, 1).Value("Invalid write reservation hash");
                document.WriteReservation(new ExcelWorkbookWriteReservationOptions {
                    ReadOnlyRecommended = true,
                    UserName = "Reviewer"
                });
            }, (package, worksheetPart) => {
                FileSharing fileSharing = package.WorkbookPart!.Workbook.GetFirstChild<FileSharing>()!;
                fileSharing.SetAttribute(new OpenXmlAttribute("reservationPassword", string.Empty, "10000"));
                package.WorkbookPart!.Workbook.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksWorkbookExtensionMetadataBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("workbook extension metadata", (document, sheet) => {
                sheet.Cell(1, 1).Value("Workbook extension metadata");
            }, (package, worksheetPart) => {
                package.WorkbookPart!.Workbook.Append(new WorkbookExtensionList(
                    new WorkbookExtension(new OpenXmlUnknownElement("test", "content", "urn:officeimo:test")) {
                        Uri = "{4F3E2D1C-0000-4000-8000-000000000001}"
                    }));
                package.WorkbookPart!.Workbook.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksWorksheetExtensionMetadataBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("worksheet extension metadata", (document, sheet) => {
                sheet.Cell(1, 1).Value("Worksheet extension metadata");
            }, (package, worksheetPart) => {
                worksheetPart.Worksheet.Append(new WorksheetExtensionList(
                    new WorksheetExtension { Uri = "{4F3E2D1C-0000-4000-8000-000000000002}" }));
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksSparklinesBeforeWriting() {
            AssertNativeXlsSaveNotSupported("sparklines", (document, sheet) => {
                sheet.Cell(1, 1).Value("Jan");
                sheet.Cell(1, 2).Value("Feb");
                sheet.Cell(2, 1).Value(10d);
                sheet.Cell(2, 2).Value(12d);
                sheet.AddSparklines("A2:B2", "C2");
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksIgnoredCalculatedColumnErrorsBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("ignored calculated-column errors", (document, sheet) => {
                sheet.Cell(1, 1).Value("Text number");
            }, (package, worksheetPart) => {
                worksheetPart.Worksheet.Append(new DocumentFormat.OpenXml.Spreadsheet.IgnoredErrors(
                    new IgnoredError {
                        SequenceOfReferences = new ListValue<StringValue> { InnerText = "A1" },
                        CalculatedColumn = true
                    }));
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksIgnoredErrorsUnsupportedCollectionMetadataBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("ignored errors with unsupported metadata", (document, sheet) => {
                sheet.Cell(1, 1).Value("Text number");
            }, (package, worksheetPart) => {
                var ignoredErrors = new DocumentFormat.OpenXml.Spreadsheet.IgnoredErrors(
                    new IgnoredError {
                        SequenceOfReferences = new ListValue<StringValue> { InnerText = "A1" },
                        NumberStoredAsText = true
                    });
                ignoredErrors.SetAttribute(new OpenXmlAttribute("customMetadata", string.Empty, "present"));
                worksheetPart.Worksheet.Append(ignoredErrors);
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksUnsupportedCellWatchReferencesBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("cell watch references outside BIFF8 worksheet limits", (document, sheet) => {
                sheet.Cell(1, 1).Value("Watched");
            }, (package, worksheetPart) => {
                worksheetPart.Worksheet.Append(new CellWatches(
                    new CellWatch { CellReference = "XFD1048576" }));
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksCellWatchesUnsupportedCollectionMetadataBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("cell watches with unsupported metadata", (document, sheet) => {
                sheet.Cell(1, 1).Value("Watched");
            }, (package, worksheetPart) => {
                var cellWatches = new CellWatches(
                    new CellWatch { CellReference = "A1" });
                cellWatches.SetAttribute(new OpenXmlAttribute("customMetadata", string.Empty, "present"));
                worksheetPart.Worksheet.Append(cellWatches);
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksAutoFilterDropdownControlMetadataBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("AutoFilter dropdown control metadata", (document, sheet) => {
                sheet.Cell(1, 1).Value("Name");
                sheet.Cell(2, 1).Value("Alpha");
                sheet.Range("A1:A2").AutoFilter();
            }, (package, worksheetPart) => {
                AutoFilter autoFilter = Assert.Single(worksheetPart.Worksheet.Elements<AutoFilter>());
                autoFilter.Append(new FilterColumn(
                    new Filters(new Filter { Val = "Alpha" })) {
                    ColumnId = 0U,
                    HiddenButton = true
                });
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksAutoFilterExtensionMetadataBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("AutoFilter extension metadata", (document, sheet) => {
                sheet.Cell(1, 1).Value("Name");
                sheet.Cell(2, 1).Value("Alpha");
                sheet.Range("A1:A2").AutoFilter();
            }, (package, worksheetPart) => {
                AutoFilter autoFilter = Assert.Single(worksheetPart.Worksheet.Elements<AutoFilter>());
                autoFilter.Append(new ExtensionList(
                    new Extension { Uri = "{4F3E2D1C-0000-4000-8000-000000000004}" }));
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksAutoFilterSortMetadataBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("AutoFilter sort metadata", (document, sheet) => {
                sheet.Cell(1, 1).Value("Name");
                sheet.Cell(2, 1).Value("Alpha");
                sheet.Range("A1:A2").AutoFilter();
            }, (package, worksheetPart) => {
                AutoFilter autoFilter = Assert.Single(worksheetPart.Worksheet.Elements<AutoFilter>());
                autoFilter.Append(new SortState { Reference = "A1:A2" });
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksAutoFilterUnsupportedMetadataBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("AutoFilter metadata", (document, sheet) => {
                sheet.Cell(1, 1).Value("Name");
                sheet.Cell(2, 1).Value("Alpha");
                sheet.Range("A1:A2").AutoFilter();
            }, (package, worksheetPart) => {
                AutoFilter autoFilter = Assert.Single(worksheetPart.Worksheet.Elements<AutoFilter>());
                autoFilter.SetAttribute(new OpenXmlAttribute("customMetadata", string.Empty, "present"));
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksAutoFilterColumnUnsupportedMetadataBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("AutoFilter column metadata", (document, sheet) => {
                sheet.Cell(1, 1).Value("Name");
                sheet.Cell(2, 1).Value("Alpha");
                sheet.Range("A1:A2").AutoFilter();
            }, (package, worksheetPart) => {
                AutoFilter autoFilter = Assert.Single(worksheetPart.Worksheet.Elements<AutoFilter>());
                var filterColumn = new FilterColumn(
                    new Filters(new Filter { Val = "Alpha" })) {
                    ColumnId = 0U
                };
                filterColumn.SetAttribute(new OpenXmlAttribute("customMetadata", string.Empty, "present"));
                autoFilter.Append(filterColumn);
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksAutoFilterCriteriaUnsupportedMetadataBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("AutoFilter criteria metadata", (document, sheet) => {
                sheet.Cell(1, 1).Value("Name");
                sheet.Cell(2, 1).Value("Alpha");
                sheet.Range("A1:A2").AutoFilter();
            }, (package, worksheetPart) => {
                AutoFilter autoFilter = Assert.Single(worksheetPart.Worksheet.Elements<AutoFilter>());
                var filters = new Filters(new Filter { Val = "Alpha" });
                filters.SetAttribute(new OpenXmlAttribute("customMetadata", string.Empty, "present"));
                autoFilter.Append(new FilterColumn(filters) {
                    ColumnId = 0U
                });
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksDuplicateAutoFilterCriteriaContainersBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("AutoFilter columns with multiple filter types", (document, sheet) => {
                sheet.Cell(1, 1).Value("Name");
                sheet.Cell(2, 1).Value("Alpha");
                sheet.Range("A1:A2").AutoFilter();
            }, (package, worksheetPart) => {
                AutoFilter autoFilter = Assert.Single(worksheetPart.Worksheet.Elements<AutoFilter>());
                autoFilter.Append(new FilterColumn(
                    new Filters(new Filter { Val = "Alpha" }),
                    new Filters(new Filter { Val = "Beta" })) {
                    ColumnId = 0U
                });
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksUnsupportedAutoFilterDateGroupCriteriaBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("AutoFilter date-group criteria", (document, sheet) => {
                PrepareAutoFilterColumn(sheet);
            }, (package, worksheetPart) => {
                AppendAutoFilterColumn(worksheetPart, new Filters(
                    new DateGroupItem {
                        Year = 2026,
                        Month = 6,
                        Day = 28,
                        DateTimeGrouping = DateTimeGroupingValues.Day
                    },
                    new DateGroupItem {
                        Year = 2026,
                        Month = 6,
                        Day = 29,
                        DateTimeGrouping = DateTimeGroupingValues.Day
                    }));
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksAutoFilterDynamicCriteriaBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("dynamic, color, icon, or extension AutoFilter criteria", (document, sheet) => {
                PrepareAutoFilterColumn(sheet);
            }, (package, worksheetPart) => {
                AppendAutoFilterColumn(worksheetPart, new DynamicFilter {
                    Type = DynamicFilterValues.ThisMonth
                });
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksAutoFilterColorCriteriaBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("dynamic, color, icon, or extension AutoFilter criteria", (document, sheet) => {
                PrepareAutoFilterColumn(sheet);
            }, (package, worksheetPart) => {
                AppendAutoFilterColumn(worksheetPart, new ColorFilter {
                    CellColor = true
                });
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksAutoFilterIconCriteriaBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("dynamic, color, icon, or extension AutoFilter criteria", (document, sheet) => {
                PrepareAutoFilterColumn(sheet);
            }, (package, worksheetPart) => {
                AppendAutoFilterColumn(worksheetPart, new IconFilter {
                    IconSet = IconSetValues.ThreeTrafficLights1,
                    IconId = 0U
                });
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksAutoFilterEqualityListsOutsideBiffLimitBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("AutoFilter equality lists with more than two values", (document, sheet) => {
                PrepareAutoFilterColumn(sheet);
            }, (package, worksheetPart) => {
                AppendAutoFilterColumn(worksheetPart, new Filters(
                    new Filter { Val = "Alpha" },
                    new Filter { Val = "Beta" },
                    new Filter { Val = "Gamma" }));
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksAutoFilterBlankPlusMultipleValuesBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("AutoFilter blank criteria combined with more than one value", (document, sheet) => {
                PrepareAutoFilterColumn(sheet);
            }, (package, worksheetPart) => {
                AppendAutoFilterColumn(worksheetPart, new Filters(
                    new Filter { Val = "Alpha" },
                    new Filter { Val = "Beta" }) {
                    Blank = true
                });
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksDuplicateWorksheetSingletonElementsBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("multiple worksheet AutoFilter", (document, sheet) => {
                sheet.Cell(1, 1).Value("Name");
                sheet.Cell(2, 1).Value("Alpha");
                sheet.Range("A1:A2").AutoFilter();
            }, (package, worksheetPart) => {
                worksheetPart.Worksheet.Append(new AutoFilter { Reference = "B1:B2" });
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksCustomSheetViewsBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("custom sheet views", (document, sheet) => {
                sheet.Cell(1, 1).Value("Custom sheet view");
            }, (package, worksheetPart) => {
                worksheetPart.Worksheet.Append(new CustomSheetViews(
                    new CustomSheetView { Guid = "{4F3E2D1C-0000-4000-8000-000000000003}" }));
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksWorksheetScenariosWithoutChangedCellsBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("worksheet scenario cell counts outside BIFF8 limits", (document, sheet) => {
                sheet.Cell(1, 1).Value("Scenario value");
            }, (package, worksheetPart) => {
                worksheetPart.Worksheet.Append(new Scenarios(
                    new Scenario { Name = "Best case" }));
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksDataConsolidationSourceReferencesBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("external data consolidation source relationships", (document, sheet) => {
                sheet.Cell(1, 1).Value("Consolidated");
            }, (package, worksheetPart) => {
                worksheetPart.Worksheet.Append(new DataConsolidate(
                    new DataReferences(
                        new DataReference {
                            Reference = "A1:A2",
                            Id = "rIdMissingExternalWorkbook"
                        })) {
                    Function = DataConsolidateFunctionValues.Sum
                });
                worksheetPart.Worksheet.Save();
            });

            PreflightPackageEdits.AssertSaveNotSupported("external data consolidation sheet-qualified source references", (document, sheet) => {
                sheet.Cell(1, 1).Value("Consolidated");
            }, (package, worksheetPart) => {
                worksheetPart.Worksheet.Append(new DataConsolidate(
                    new DataReferences(
                        new DataReference {
                            Reference = "A1:A2",
                            Sheet = "Source",
                            Id = "rIdExternalWorkbook"
                        })) {
                    Function = DataConsolidateFunctionValues.Sum
                });
                worksheetPart.Worksheet.Save();
            });

            PreflightPackageEdits.AssertSaveNotSupported("named data consolidation source references with explicit cell ranges", (document, sheet) => {
                sheet.Cell(1, 1).Value("Consolidated");
            }, (package, worksheetPart) => {
                worksheetPart.Worksheet.Append(new DataConsolidate(
                    new DataReferences(
                        new DataReference {
                            Name = "LocalSource",
                            Sheet = "Source",
                            Reference = "A1:A2"
                        })) {
                    Function = DataConsolidateFunctionValues.Sum
                });
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksDataConsolidationSourceReferenceCollectionMetadataBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("data consolidation source references", (document, sheet) => {
                sheet.Cell(1, 1).Value("Consolidated");
            }, (package, worksheetPart) => {
                var dataReferences = new DataReferences(
                    new DataReference {
                        Reference = "A1:A2",
                        Sheet = "Source"
                    });
                dataReferences.SetAttribute(new OpenXmlAttribute("customMetadata", string.Empty, "present"));
                worksheetPart.Worksheet.Append(new DataConsolidate(dataReferences) {
                    Function = DataConsolidateFunctionValues.Sum
                });
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksDataValidationCollectionMetadataBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("data validation collection metadata", (document, sheet) => {
                sheet.Cell(1, 1).Value("Amount");
                sheet.Cell(2, 1).Value(5d);
            }, (package, worksheetPart) => {
                var validations = new DataValidations {
                    Count = 1U
                };
                validations.SetAttribute(new OpenXmlAttribute("xWindow", string.Empty, "42"));
                validations.Append(new DataValidation(
                    new Formula1("1"),
                    new Formula2("10")) {
                    Type = DataValidationValues.Whole,
                    Operator = DataValidationOperatorValues.Between,
                    SequenceOfReferences = new ListValue<StringValue> { InnerText = "A2:A2" }
                });
                worksheetPart.Worksheet.Append(validations);
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksDuplicateDataValidationCollectionsBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("multiple worksheet data-validation collections", (document, sheet) => {
                sheet.Cell(1, 1).Value("Amount");
                sheet.Cell(2, 1).Value(5d);
                sheet.Cell(3, 1).Value(7d);
            }, (package, worksheetPart) => {
                worksheetPart.Worksheet.Append(new DataValidations(
                    new DataValidation(
                        new Formula1("1"),
                        new Formula2("10")) {
                        Type = DataValidationValues.Whole,
                        Operator = DataValidationOperatorValues.Between,
                        SequenceOfReferences = new ListValue<StringValue> { InnerText = "A2:A2" }
                    }) {
                    Count = 1U
                });
                worksheetPart.Worksheet.Append(new DataValidations(
                    new DataValidation(
                        new Formula1("1"),
                        new Formula2("10")) {
                        Type = DataValidationValues.Whole,
                        Operator = DataValidationOperatorValues.Between,
                        SequenceOfReferences = new ListValue<StringValue> { InnerText = "A3:A3" }
                    }) {
                    Count = 1U
                });
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksDuplicateDataValidationFormula1ElementsBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("data validation formulas with duplicate Formula1 elements", (document, sheet) => {
                sheet.Cell(1, 1).Value("Amount");
                sheet.Cell(2, 1).Value(5d);
            }, (package, worksheetPart) => {
                var validation = new DataValidation(
                    new Formula1("1"),
                    new Formula1("2"),
                    new Formula2("10")) {
                    Type = DataValidationValues.Whole,
                    Operator = DataValidationOperatorValues.Between,
                    SequenceOfReferences = new ListValue<StringValue> { InnerText = "A2:A2" }
                };
                worksheetPart.Worksheet.Append(new DataValidations(validation) { Count = 1U });
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksDuplicateDataValidationFormula2ElementsBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("data validation formulas with duplicate Formula2 elements", (document, sheet) => {
                sheet.Cell(1, 1).Value("Amount");
                sheet.Cell(2, 1).Value(5d);
            }, (package, worksheetPart) => {
                var validation = new DataValidation(
                    new Formula1("1"),
                    new Formula2("10"),
                    new Formula2("20")) {
                    Type = DataValidationValues.Whole,
                    Operator = DataValidationOperatorValues.Between,
                    SequenceOfReferences = new ListValue<StringValue> { InnerText = "A2:A2" }
                };
                worksheetPart.Worksheet.Append(new DataValidations(validation) { Count = 1U });
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_RejectsMalformedDataValidationFlag() {
            using var source = ExcelDocument.Create();
            ExcelSheet sheet = source.AddSheet("Input");
            sheet.Cell(1, 1).Value("Count");
            sheet.Cell(2, 1).Value(5d);

            using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(source, package => {
                var validation = new DataValidation(new Formula1("1"), new Formula2("10")) {
                    Type = DataValidationValues.Whole,
                    Operator = DataValidationOperatorValues.Between,
                    SequenceOfReferences = new ListValue<StringValue> { InnerText = "A2" }
                };
                validation.SetAttribute(new OpenXmlAttribute("showErrorMessage", string.Empty, "yes"));
                PreflightPackageEdits.Worksheet(package, "Input").Worksheet.Append(new DataValidations(validation) { Count = 1U });
            });

            Assert.Throws<FormatException>(() =>
                document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls }));
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksDataValidationFormula1UnsupportedMetadataBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("data validation formula metadata", (document, sheet) => {
                sheet.Cell(1, 1).Value("Amount");
                sheet.Cell(2, 1).Value(5d);
            }, (package, worksheetPart) => {
                var formula = new Formula1("1");
                formula.SetAttribute(new OpenXmlAttribute("customMetadata", string.Empty, "present"));
                var validation = new DataValidation(
                    formula,
                    new Formula2("10")) {
                    Type = DataValidationValues.Whole,
                    Operator = DataValidationOperatorValues.Between,
                    SequenceOfReferences = new ListValue<StringValue> { InnerText = "A2:A2" }
                };
                worksheetPart.Worksheet.Append(new DataValidations(validation) { Count = 1U });
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksDataValidationFormula2UnsupportedMetadataBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("data validation formula metadata", (document, sheet) => {
                sheet.Cell(1, 1).Value("Amount");
                sheet.Cell(2, 1).Value(5d);
            }, (package, worksheetPart) => {
                var formula = new Formula2("10");
                formula.SetAttribute(new OpenXmlAttribute("customMetadata", string.Empty, "present"));
                var validation = new DataValidation(
                    new Formula1("1"),
                    formula) {
                    Type = DataValidationValues.Whole,
                    Operator = DataValidationOperatorValues.Between,
                    SequenceOfReferences = new ListValue<StringValue> { InnerText = "A2:A2" }
                };
                worksheetPart.Worksheet.Append(new DataValidations(validation) { Count = 1U });
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksDataValidationExtensionMetadataBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("data validation extension metadata", (document, sheet) => {
                sheet.Cell(1, 1).Value("Amount");
                sheet.Cell(2, 1).Value(5d);
            }, (package, worksheetPart) => {
                var validation = new DataValidation(
                    new Formula1("1"),
                    new Formula2("10")) {
                    Type = DataValidationValues.Whole,
                    Operator = DataValidationOperatorValues.Between,
                    SequenceOfReferences = new ListValue<StringValue> { InnerText = "A2:A2" }
                };
                validation.Append(new ExtensionList(
                    new Extension { Uri = "{4F3E2D1C-0000-4000-8000-000000000005}" }));
                worksheetPart.Worksheet.Append(new DataValidations(validation) { Count = 1U });
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksDataValidationImeModeMetadataBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("data validation IME mode metadata", (document, sheet) => {
                sheet.Cell(1, 1).Value("Input");
                sheet.Cell(2, 1).Value("Alpha");
            }, (package, worksheetPart) => {
                var validation = new DataValidation(
                    new Formula1("1"),
                    new Formula2("10")) {
                    Type = DataValidationValues.TextLength,
                    Operator = DataValidationOperatorValues.Between,
                    SequenceOfReferences = new ListValue<StringValue> { InnerText = "A2:A2" }
                };
                validation.SetAttribute(new OpenXmlAttribute("imeMode", string.Empty, "hiragana"));
                worksheetPart.Worksheet.Append(new DataValidations(validation) { Count = 1U });
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksDataValidationFormulasOutsideNativeSubsetBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("data validation formulas outside the native XLS formula subset", (document, sheet) => {
                PrepareDataValidation(sheet);
            }, (package, worksheetPart) => {
                AppendDataValidation(worksheetPart, new DataValidation(
                    new Formula1("SUM(Table1[Amount])>0")) {
                    Type = DataValidationValues.Custom,
                    SequenceOfReferences = new ListValue<StringValue> { InnerText = "A2:A2" }
                });
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksMissingRequiredDataValidationFormulasBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("data validation formulas are required for this validation type", (document, sheet) => {
                PrepareDataValidation(sheet);
            }, (package, worksheetPart) => {
                AppendDataValidation(worksheetPart, new DataValidation {
                    Type = DataValidationValues.Whole,
                    Operator = DataValidationOperatorValues.Between,
                    SequenceOfReferences = new ListValue<StringValue> { InnerText = "A2:A2" }
                });
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksInvalidDataValidationRangesBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("data validation ranges", (document, sheet) => {
                PrepareDataValidation(sheet);
            }, (package, worksheetPart) => {
                AppendDataValidation(worksheetPart, new DataValidation(
                    new Formula1("1"),
                    new Formula2("10")) {
                    Type = DataValidationValues.Whole,
                    Operator = DataValidationOperatorValues.Between,
                    SequenceOfReferences = new ListValue<StringValue> { InnerText = "NotARange" }
                });
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksTooManyDataValidationRangesBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("data validation range counts outside BIFF8 limits", (document, sheet) => {
                PrepareDataValidation(sheet);
            }, (package, worksheetPart) => {
                string ranges = string.Join(" ", Enumerable.Range(1, 433).Select(row => "A" + row.ToString(CultureInfo.InvariantCulture)));
                AppendDataValidation(worksheetPart, new DataValidation(
                    new Formula1("1"),
                    new Formula2("10")) {
                    Type = DataValidationValues.Whole,
                    Operator = DataValidationOperatorValues.Between,
                    SequenceOfReferences = new ListValue<StringValue> { InnerText = ranges }
                });
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksDataValidationRangesOutsideBiffLimitsBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("data validation ranges outside BIFF8 worksheet limits", (document, sheet) => {
                PrepareDataValidation(sheet);
            }, (package, worksheetPart) => {
                AppendDataValidation(worksheetPart, new DataValidation(
                    new Formula1("1"),
                    new Formula2("10")) {
                    Type = DataValidationValues.Whole,
                    Operator = DataValidationOperatorValues.Between,
                    SequenceOfReferences = new ListValue<StringValue> { InnerText = "XFE1:XFE1" }
                });
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksConditionalFormattingPivotMetadataBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("conditional formatting pivot metadata", (document, sheet) => {
                sheet.Cell(1, 1).Value(5d);
            }, (package, worksheetPart) => {
                worksheetPart.Worksheet.Append(new ConditionalFormatting(
                    new ConditionalFormattingRule(
                        new Formula("A1>0")) {
                        Type = ConditionalFormatValues.Expression,
                        Priority = 1
                    }) {
                    Pivot = true,
                    SequenceOfReferences = new ListValue<StringValue> { InnerText = "A1:A1" }
                });
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksConditionalFormattingExtensionMetadataBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("conditional formatting extension metadata", (document, sheet) => {
                sheet.Cell(1, 1).Value(5d);
            }, (package, worksheetPart) => {
                var conditionalFormatting = new ConditionalFormatting(
                    new ConditionalFormattingRule(
                        new Formula("A1>0")) {
                        Type = ConditionalFormatValues.Expression,
                        Priority = 1
                    }) {
                    SequenceOfReferences = new ListValue<StringValue> { InnerText = "A1:A1" }
                };
                conditionalFormatting.Append(new ExtensionList(
                    new Extension { Uri = "{4F3E2D1C-0000-4000-8000-000000000006}" }));
                worksheetPart.Worksheet.Append(conditionalFormatting);
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksConditionalFormattingUnsupportedMetadataBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("conditional formatting metadata", (document, sheet) => {
                sheet.Cell(1, 1).Value(5d);
            }, (package, worksheetPart) => {
                var conditionalFormatting = new ConditionalFormatting(
                    new ConditionalFormattingRule(
                        new Formula("A1>0")) {
                        Type = ConditionalFormatValues.Expression,
                        Priority = 1
                    }) {
                    SequenceOfReferences = new ListValue<StringValue> { InnerText = "A1:A1" }
                };
                conditionalFormatting.SetAttribute(new OpenXmlAttribute("customMetadata", string.Empty, "present"));
                worksheetPart.Worksheet.Append(conditionalFormatting);
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksConditionalFormattingRuleUnsupportedMetadataBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("conditional formatting rule metadata", (document, sheet) => {
                sheet.Cell(1, 1).Value(5d);
            }, (package, worksheetPart) => {
                var rule = new ConditionalFormattingRule(
                    new Formula("A1>0")) {
                    Type = ConditionalFormatValues.Expression,
                    Priority = 1
                };
                rule.SetAttribute(new OpenXmlAttribute("customMetadata", string.Empty, "present"));

                worksheetPart.Worksheet.Append(new ConditionalFormatting(rule) {
                    SequenceOfReferences = new ListValue<StringValue> { InnerText = "A1:A1" }
                });
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksConditionalFormattingFormulaUnsupportedMetadataBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("conditional formatting formula metadata", (document, sheet) => {
                sheet.Cell(1, 1).Value(5d);
            }, (package, worksheetPart) => {
                var formula = new Formula("A1>0");
                formula.SetAttribute(new OpenXmlAttribute("customMetadata", string.Empty, "present"));

                worksheetPart.Worksheet.Append(new ConditionalFormatting(
                    new ConditionalFormattingRule(formula) {
                        Type = ConditionalFormatValues.Expression,
                        Priority = 1
                    }) {
                    SequenceOfReferences = new ListValue<StringValue> { InnerText = "A1:A1" }
                });
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksConditionalFormattingDifferentialFormatsBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("conditional formatting differential formats", (document, sheet) => {
                sheet.Cell(1, 1).Value(5d);
            }, (package, worksheetPart) => {
                worksheetPart.Worksheet.Append(new ConditionalFormatting(
                    new ConditionalFormattingRule(
                        new Formula("A1>0")) {
                        Type = ConditionalFormatValues.Expression,
                        FormatId = 0U,
                        Priority = 1
                    }) {
                    SequenceOfReferences = new ListValue<StringValue> { InnerText = "A1:A1" }
                });
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksConditionalFormattingVisualPayloadsBeforeWriting() {
            AssertNativeXlsSaveNotSupported("conditional formatting visual or extension payloads", (document, sheet) => {
                sheet.Cell(1, 1).Value(5d);
                sheet.Range("A1:A1").ConditionalFormat().ColorScale(global::OfficeIMO.OfficeColor.FromRgba(0xFF, 0x00, 0x00, 0xFF), global::OfficeIMO.OfficeColor.FromRgba(0x00, 0xFF, 0x00, 0xFF));
            });

            AssertNativeXlsSaveNotSupported("conditional formatting visual or extension payloads", (document, sheet) => {
                sheet.Cell(1, 1).Value(5d);
                sheet.Range("A1:A1").ConditionalFormat().IconSet();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksUnsupportedConditionalFormattingRuleTypesBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("conditional formatting rule types outside the BIFF8 classic rule subset", (document, sheet) => {
                sheet.Cell(1, 1).Value(5d);
            }, (package, worksheetPart) => {
                worksheetPart.Worksheet.Append(new ConditionalFormatting(
                    new ConditionalFormattingRule {
                        Type = ConditionalFormatValues.DataBar,
                        Priority = 1
                    }) {
                    SequenceOfReferences = new ListValue<StringValue> { InnerText = "A1:A1" }
                });
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksUnsupportedConditionalFormattingOperatorsBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("conditional formatting operators outside the BIFF8 classic rule subset", (document, sheet) => {
                sheet.Cell(1, 1).Value("Ready");
            }, (package, worksheetPart) => {
                worksheetPart.Worksheet.Append(new ConditionalFormatting(
                    new ConditionalFormattingRule(
                        new Formula("\"Ready\"")) {
                        Type = ConditionalFormatValues.CellIs,
                        Operator = ConditionalFormattingOperatorValues.ContainsText,
                        Priority = 1
                    }) {
                    SequenceOfReferences = new ListValue<StringValue> { InnerText = "A1:A1" }
                });
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksConditionalFormattingFormulasOutsideNativeSubsetBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("conditional formatting formulas outside the native XLS formula subset", (document, sheet) => {
                sheet.Cell(1, 1).Value(5d);
            }, (package, worksheetPart) => {
                worksheetPart.Worksheet.Append(new ConditionalFormatting(
                    new ConditionalFormattingRule(
                        new Formula("SUM(Table1[Amount])>0")) {
                        Type = ConditionalFormatValues.Expression,
                        Priority = 1
                    }) {
                    SequenceOfReferences = new ListValue<StringValue> { InnerText = "A1:A1" }
                });
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksConditionalFormattingFormulaBackedMultiRangesBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("conditional formatting formula-backed rule ranges outside the native XLS subset", (document, sheet) => {
                sheet.Cell(1, 1).Value(5d);
                sheet.Cell(1, 3).Value(5d);
            }, (package, worksheetPart) => {
                worksheetPart.Worksheet.Append(new ConditionalFormatting(
                    new ConditionalFormattingRule {
                        Type = ConditionalFormatValues.DuplicateValues,
                        Priority = 1
                    }) {
                    SequenceOfReferences = new ListValue<StringValue> { InnerText = "A1:A1 C1:C1" }
                });
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksInvalidConditionalFormattingRangesBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("conditional formatting ranges", (document, sheet) => {
                sheet.Cell(1, 1).Value(5d);
            }, (package, worksheetPart) => {
                worksheetPart.Worksheet.Append(new ConditionalFormatting(
                    new ConditionalFormattingRule(
                        new Formula("A1>0")) {
                        Type = ConditionalFormatValues.Expression,
                        Priority = 1
                    }) {
                    SequenceOfReferences = new ListValue<StringValue> { InnerText = "NotARange" }
                });
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksTooManyConditionalFormattingRangesBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("conditional formatting range counts outside BIFF8 limits", (document, sheet) => {
                sheet.Cell(1, 1).Value(5d);
            }, (package, worksheetPart) => {
                string ranges = string.Join(" ", Enumerable.Range(1, 8193).Select(row => "A" + row.ToString(CultureInfo.InvariantCulture)));

                worksheetPart.Worksheet.Append(new ConditionalFormatting(
                    new ConditionalFormattingRule(
                        new Formula("A1>0")) {
                        Type = ConditionalFormatValues.Expression,
                        Priority = 1
                    }) {
                    SequenceOfReferences = new ListValue<StringValue> { InnerText = ranges }
                });
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksConditionalFormattingRangesOutsideBiffLimitsBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("conditional formatting ranges outside BIFF8 worksheet limits", (document, sheet) => {
                sheet.Cell(1, 1).Value(5d);
            }, (package, worksheetPart) => {
                worksheetPart.Worksheet.Append(new ConditionalFormatting(
                    new ConditionalFormattingRule(
                        new Formula("A1>0")) {
                        Type = ConditionalFormatValues.Expression,
                        Priority = 1
                    }) {
                    SequenceOfReferences = new ListValue<StringValue> { InnerText = "XFE1:XFE1" }
                });
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksUnsupportedWorksheetCalculationPropertiesBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("worksheet calculation properties", (document, sheet) => {
                sheet.Cell(1, 1).Value("Sheet calculation");
            }, (package, worksheetPart) => {
                var properties = new SheetCalculationProperties {
                    FullCalculationOnLoad = true
                };
                properties.SetAttribute(new OpenXmlAttribute("unsupported", string.Empty, "1"));
                worksheetPart.Worksheet.Append(properties);
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksUnsupportedWorkbookCalculationPropertiesBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("workbook calculation properties", (document, sheet) => {
                sheet.Cell(1, 1).Value("Workbook calculation");
            }, (package, worksheetPart) => {
                var properties = new CalculationProperties { FullCalculationOnLoad = true };
                properties.SetAttribute(new OpenXmlAttribute("unsupported", string.Empty, "1"));
                package.WorkbookPart!.Workbook.Append(properties);
                package.WorkbookPart!.Workbook.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksDuplicateWorkbookSingletonElementsBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("multiple workbook calculation property elements", (document, sheet) => {
                sheet.Cell(1, 1).Value("Duplicate workbook calculation");
            }, (package, worksheetPart) => {
                package.WorkbookPart!.Workbook.RemoveAllChildren<CalculationProperties>();
                package.WorkbookPart!.Workbook.Append(new CalculationProperties {
                    CalculationMode = CalculateModeValues.Manual
                });
                package.WorkbookPart!.Workbook.Append(new CalculationProperties {
                    CalculationMode = CalculateModeValues.Auto
                });
                package.WorkbookPart!.Workbook.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksUnsupportedWorksheetPhoneticSettingsBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("worksheet phonetic settings", (document, sheet) => {
                sheet.Cell(1, 1).Value("Phonetic settings");
            }, (package, worksheetPart) => {
                var properties = new PhoneticProperties {
                    FontId = 0U
                };
                properties.SetAttribute(new OpenXmlAttribute("unsupported", string.Empty, "1"));
                worksheetPart.Worksheet.Append(properties);
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksHeaderFooterImagesBeforeWriting() {
            AssertNativeXlsSaveNotSupported("header or footer images", (document, sheet) => {
                sheet.Cell(1, 1).Value("Header image");
                sheet.PageSetup.Header.Center.Image(HeaderFooterEscapesTestImage(), width: OfficeLength.Points(24D), height: OfficeLength.Points(16D));
            });

            AssertNativeXlsSaveNotSupported("header or footer images", (document, sheet) => {
                sheet.Cell(1, 1).Value("Footer image");
                sheet.PageSetup.Footer.Center.Image(HeaderFooterEscapesTestImage(), width: OfficeLength.Points(24D), height: OfficeLength.Points(16D));
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksOversizedHeaderFooterTextBeforeWriting() {
            AssertNativeXlsSaveNotSupported("header or footer text lengths outside BIFF8 limits", (document, sheet) => {
                sheet.Cell(1, 1).Value("Oversized header");
                sheet.PageSetup.Header.Center.Text = new string('H', 70000);
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksOversizedHeaderFooterExtensionTextBeforeWriting() {
            AssertNativeXlsSaveNotSupported("header or footer text lengths outside BIFF8 limits", (document, sheet) => {
                sheet.Cell(1, 1).Value("Oversized first-page header");
                sheet.PageSetup.FirstPageHeader.Center.Text = new string('F', 70000);
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksCustomWorkbookViewsBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("custom workbook views", (document, sheet) => {
                sheet.Cell(1, 1).Value("Custom workbook view");
            }, (package, worksheetPart) => {
                Workbook workbook = package.WorkbookPart!.Workbook;
                workbook.RemoveAllChildren<CustomWorkbookViews>();
                var customWorkbookViews = new CustomWorkbookViews(new CustomWorkbookView());
                Sheets? sheets = workbook.GetFirstChild<Sheets>();
                if (sheets != null) {
                    workbook.InsertBefore(customWorkbookViews, sheets);
                } else {
                    workbook.Append(customWorkbookViews);
                }

                workbook.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksVbaProjectsBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("VBA projects or macros", (document, sheet) => {
                sheet.Cell(1, 1).Value("Macro workbook");
            }, (package, worksheetPart) => {
                VbaProjectPart vbaProjectPart = package.WorkbookPart!.AddNewPart<VbaProjectPart>();
                using var stream = new MemoryStream(new byte[] { 1, 2, 3, 4 });
                vbaProjectPart.FeedData(stream);
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksCustomXmlPartsBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("custom XML parts", (document, sheet) => {
                sheet.Cell(1, 1).Value("Custom XML");
            }, (package, worksheetPart) => {
                CustomXmlPart customXmlPart = package.WorkbookPart!.AddCustomXmlPart(CustomXmlPartType.CustomXml);
                using var stream = new MemoryStream(Encoding.UTF8.GetBytes("<metadata><owner>OfficeIMO</owner></metadata>"));
                customXmlPart.FeedData(stream);
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksWorkbookDataPartRelationshipsBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("data part relationships", (document, sheet) => {
                sheet.Cell(1, 1).Value("Workbook data relationship");
            }, (package, worksheetPart) => {
                AddMediaDataReference(package, package.WorkbookPart!);
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksWorksheetDataPartRelationshipsBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("data part relationships", (document, sheet) => {
                sheet.Cell(1, 1).Value("Worksheet data relationship");
            }, (package, worksheetPart) => {
                AddMediaDataReference(package, worksheetPart);
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksThreadedCommentsBeforeWriting() {
            AssertNativeXlsSaveNotSupported("threaded comments", (document, sheet) => {
                sheet.Cell(1, 1).Value("Threaded");
                sheet.AddThreadedComment("A1", "Review this before release", "Modern Reviewer");
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksCommentObjectFillMetadataBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("comment object fill metadata", (document, sheet) => {
                sheet.Cell(1, 1).Value("Custom comment fill");
                sheet.SetLegacyComment(1, 1, "Supported text with unsupported fill", "Reviewer", visible: false, anchor: null);
            }, (package, worksheetPart) => {
                SetCommentVmlFillColor(worksheetPart, "#ffcccc");
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksCommentObjectLineMetadataBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("comment object line metadata", (document, sheet) => {
                sheet.Cell(1, 1).Value("Custom comment outline");
                sheet.SetLegacyComment(1, 1, "Supported text with unsupported outline", "Reviewer", visible: false, anchor: null);
            }, (package, worksheetPart) => {
                SetCommentVmlLineColor(worksheetPart, "#cc0000");
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksCommentObjectShadowMetadataBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("comment object shadow metadata", (document, sheet) => {
                sheet.Cell(1, 1).Value("Custom comment shadow");
                sheet.SetLegacyComment(1, 1, "Supported text with unsupported shadow", "Reviewer", visible: false, anchor: null);
            }, (package, worksheetPart) => {
                SetCommentVmlShadowColor(worksheetPart, "#666666");
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksCommentObjectTextboxMetadataBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("comment object textbox metadata", (document, sheet) => {
                sheet.Cell(1, 1).Value("Custom comment textbox");
                sheet.SetLegacyComment(1, 1, "Supported text with unsupported textbox", "Reviewer", visible: false, anchor: null);
            }, (package, worksheetPart) => {
                SetCommentVmlTextboxStyle(worksheetPart, "mso-direction-alt:auto;mso-fit-shape-to-text:t");
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksCommentObjectClientMetadataBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("comment object client metadata", (document, sheet) => {
                sheet.Cell(1, 1).Value("Custom comment client data");
                sheet.SetLegacyComment(1, 1, "Supported text with unsupported client data", "Reviewer", visible: false, anchor: null);
            }, (package, worksheetPart) => {
                AddCommentVmlClientDataElement(worksheetPart, "TextHAlign", "Center");
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksCommentObjectShapeMetadataBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("comment object shape metadata", (document, sheet) => {
                sheet.Cell(1, 1).Value("Custom comment shape");
                sheet.SetLegacyComment(1, 1, "Supported text with unsupported shape style", "Reviewer", visible: false, anchor: null);
            }, (package, worksheetPart) => {
                SetCommentVmlShapeStyle(worksheetPart, "position:absolute;margin-left:4pt;margin-top:0pt;width:108pt;height:59pt;z-index:1;visibility:hidden");
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksCommentObjectPathMetadataBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("comment object shape metadata", (document, sheet) => {
                sheet.Cell(1, 1).Value("Custom comment path");
                sheet.SetLegacyComment(1, 1, "Supported text with unsupported path", "Reviewer", visible: false, anchor: null);
            }, (package, worksheetPart) => {
                SetCommentVmlPathConnectType(worksheetPart, "rect");
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksChartSheetsBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("unsupported sheet types", (document, sheet) => {
                sheet.Cell(1, 1).Value("Chart sheet marker");
            }, (package, worksheetPart) => {
                package.WorkbookPart!.AddNewPart<ChartsheetPart>();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksDialogSheetsBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("unsupported sheet types", (document, sheet) => {
                sheet.Cell(1, 1).Value("Dialog sheet marker");
            }, (package, worksheetPart) => {
                package.WorkbookPart!.AddNewPart<DialogsheetPart>();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksMacroSheetsBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("unsupported sheet types", (document, sheet) => {
                sheet.Cell(1, 1).Value("Macro sheet marker");
            }, (package, worksheetPart) => {
                package.WorkbookPart!.AddNewPart<MacroSheetPart>();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksInternationalMacroSheetsBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("unsupported sheet types", (document, sheet) => {
                sheet.Cell(1, 1).Value("International macro sheet marker");
            }, (package, worksheetPart) => {
                package.WorkbookPart!.AddNewPart<InternationalMacroSheetPart>();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksPivotTableMarkersBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("PivotTables", (document, sheet) => {
                sheet.Cell(1, 1).Value("Pivot marker");
            }, (package, worksheetPart) => {
                package.WorkbookPart!.Workbook.Append(new PivotCaches(
                    new PivotCache {
                        CacheId = 1U,
                        Id = "rIdPivotCache"
                    }));
                package.WorkbookPart!.Workbook.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksExternalWorkbookLinksBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("external workbook links", (document, sheet) => {
                sheet.Cell(1, 1).Value("External link");
            }, (package, worksheetPart) => {
                package.WorkbookPart!.Workbook.Append(new ExternalReferences(
                    new ExternalReference {
                        Id = "rIdExternalWorkbook"
                    }));
                package.WorkbookPart!.Workbook.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksConnectionsAndQueryTablesBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("connections or query tables", (document, sheet) => {
                sheet.Cell(1, 1).Value("Connection");
            }, (package, worksheetPart) => {
                ExtendedPart connectionPart = package.WorkbookPart!.AddExtendedPart(
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/connections",
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.connections+xml",
                    "xml");
                using (var stream = new MemoryStream(Encoding.UTF8.GetBytes("<connections xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" count=\"1\"><connection id=\"1\" name=\"SalesConnection\" type=\"5\" refreshedVersion=\"7\"/></connections>"))) {
                    connectionPart.FeedData(stream);
                }

                ExtendedPart queryTablePart = worksheetPart.AddExtendedPart(
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/queryTable",
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.queryTable+xml",
                    "xml");
                using var queryStream = new MemoryStream(Encoding.UTF8.GetBytes("<queryTable xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" name=\"SalesQuery\" connectionId=\"1\"/>"));
                queryTablePart.FeedData(queryStream);
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksEmbeddedOlePackagesBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("embedded OLE objects or packages", (document, sheet) => {
                sheet.Cell(1, 1).Value("Embedded package");
            }, (package, worksheetPart) => {
                EmbeddedPackagePart embeddedPackagePart = worksheetPart.AddEmbeddedPackagePart(EmbeddedPackagePartType.Xlsx);
                using var stream = new MemoryStream(new byte[] { 5, 6, 7, 8 });
                embeddedPackagePart.FeedData(stream);
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksEmbeddedOleObjectsBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("embedded OLE objects or packages", (document, sheet) => {
                sheet.Cell(1, 1).Value("Embedded object");
            }, (package, worksheetPart) => {
                EmbeddedObjectPart embeddedObjectPart = worksheetPart.AddEmbeddedObjectPart("application/vnd.openxmlformats-officedocument.oleObject");
                using var stream = new MemoryStream(new byte[] { 9, 10, 11, 12 });
                embeddedObjectPart.FeedData(stream);
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksFormControlsBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("form controls", (document, sheet) => {
                sheet.Cell(1, 1).Value("Form control");
            }, (package, worksheetPart) => {
                const string controlsXml = "<x:controls xmlns:x=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><x:control shapeId=\"1026\" name=\"ApproveButton\" r:id=\"rIdControl1\" /></x:controls>";
                worksheetPart.Worksheet.Append(new Controls(controlsXml));
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksWorksheetSlicersBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("slicers or timelines", (document, sheet) => {
                sheet.Cell(1, 1).Value("Worksheet slicer");
            }, (package, worksheetPart) => {
                worksheetPart.AddNewPart<SlicersPart>();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksWorksheetTimelinesBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("slicers or timelines", (document, sheet) => {
                sheet.Cell(1, 1).Value("Worksheet timeline");
            }, (package, worksheetPart) => {
                worksheetPart.AddNewPart<TimeLinePart>();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksWorkbookMetadataExtensionsBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("workbook metadata extensions", (document, sheet) => {
                sheet.Cell(1, 1).Value("Metadata extension");
            }, (package, worksheetPart) => {
                using var metadata = new MemoryStream(System.Text.Encoding.UTF8.GetBytes(
                    "<metadata xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><metadataTypes count=\"1\"><metadataType name=\"XLRICHVALUE\" minSupportedVersion=\"120000\"/></metadataTypes></metadata>"));
                package.WorkbookPart!.AddNewPart<CellMetadataPart>().FeedData(metadata);
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksRichDataFeaturesBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("rich data features", (document, sheet) => {
                sheet.Cell(1, 1).Value("Rich data");
            }, (package, worksheetPart) => {
                package.WorkbookPart!.AddNewPart<RdRichValuePart>();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksRichStylesBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("rich styles", (document, sheet) => {
                sheet.Cell(1, 1).Value("Rich styles");
            }, (package, worksheetPart) => {
                package.WorkbookPart!.AddNewPart<RichStylesPart>();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksDuplicateCellFontPropertiesBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("cell font properties with duplicate font name elements", (document, sheet) => {
                sheet.Cell(1, 1).Value("Duplicate font");
                sheet.Cell(1, 1).FontFamily("Arial");
            }, (package, worksheetPart) => {
                Stylesheet stylesheet = package.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
                Cell cell = worksheetPart.Worksheet.Descendants<Cell>().Single();
                uint baseStyleIndex = cell.StyleIndex?.Value ?? 0U;
                CellFormat baseFormat = stylesheet.CellFormats!.Elements<CellFormat>().ElementAt((int)baseStyleIndex);
                var duplicateFont = new Font(
                    new FontName { Val = "Arial" },
                    new FontName { Val = "Calibri" });
                stylesheet.Fonts!.Append(duplicateFont);
                stylesheet.Fonts.Count = (uint)stylesheet.Fonts.Count();

                var duplicateFontFormat = (CellFormat)baseFormat.CloneNode(true);
                duplicateFontFormat.FontId = stylesheet.Fonts.Count!.Value - 1U;
                duplicateFontFormat.ApplyFont = true;
                stylesheet.CellFormats.Append(duplicateFontFormat);
                stylesheet.CellFormats.Count = (uint)stylesheet.CellFormats.Count();
                cell.StyleIndex = stylesheet.CellFormats.Count!.Value - 1U;
                stylesheet.Save();
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksUnsupportedCellFontMetadataBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("cell font properties with unsupported metadata", (document, sheet) => {
                sheet.Cell(1, 1).Value("Font metadata");
                sheet.Cell(1, 1).FontFamily("Arial");
            }, (package, worksheetPart) => {
                Stylesheet stylesheet = package.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
                Cell cell = worksheetPart.Worksheet.Descendants<Cell>().Single();
                uint baseStyleIndex = cell.StyleIndex?.Value ?? 0U;
                CellFormat baseFormat = stylesheet.CellFormats!.Elements<CellFormat>().ElementAt((int)baseStyleIndex);
                var metadataFont = new Font(new FontName { Val = "Arial" });
                var unknown = new OpenXmlUnknownElement(string.Empty, "glow", "http://schemas.openxmlformats.org/spreadsheetml/2006/main");
                unknown.SetAttribute(new OpenXmlAttribute("val", string.Empty, "1"));
                metadataFont.AppendChild(unknown);
                stylesheet.Fonts!.Append(metadataFont);
                stylesheet.Fonts.Count = (uint)stylesheet.Fonts.Count();

                var metadataFontFormat = (CellFormat)baseFormat.CloneNode(true);
                metadataFontFormat.FontId = stylesheet.Fonts.Count!.Value - 1U;
                metadataFontFormat.ApplyFont = true;
                stylesheet.CellFormats.Append(metadataFontFormat);
                stylesheet.CellFormats.Count = (uint)stylesheet.CellFormats.Count();
                cell.StyleIndex = stylesheet.CellFormats.Count!.Value - 1U;
                stylesheet.Save();
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksDuplicateFillStyleChildrenBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("fill style with duplicate foreground color elements", (document, sheet) => {
                sheet.Cell(1, 1).Value("Duplicate fill");
                sheet.Cell(1, 1).FillColor(global::OfficeIMO.OfficeColor.Parse("#ABCDEF"));
            }, (package, worksheetPart) => {
                Stylesheet stylesheet = package.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
                Cell cell = worksheetPart.Worksheet.Descendants<Cell>().Single();
                uint baseStyleIndex = cell.StyleIndex?.Value ?? 0U;
                CellFormat baseFormat = stylesheet.CellFormats!.Elements<CellFormat>().ElementAt((int)baseStyleIndex);
                var duplicateFill = new Fill(new PatternFill {
                    PatternType = PatternValues.Solid,
                    ForegroundColor = new ForegroundColor { Rgb = "FF123456" },
                    BackgroundColor = new BackgroundColor { Indexed = 64U }
                });
                duplicateFill.PatternFill!.Append(new ForegroundColor { Rgb = "FF654321" });
                stylesheet.Fills!.Append(duplicateFill);
                stylesheet.Fills.Count = (uint)stylesheet.Fills.Count();

                var duplicateFillFormat = (CellFormat)baseFormat.CloneNode(true);
                duplicateFillFormat.FillId = stylesheet.Fills.Count!.Value - 1U;
                duplicateFillFormat.ApplyFill = true;
                stylesheet.CellFormats.Append(duplicateFillFormat);
                stylesheet.CellFormats.Count = (uint)stylesheet.CellFormats.Count();
                cell.StyleIndex = stylesheet.CellFormats.Count!.Value - 1U;
                stylesheet.Save();
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksDuplicateBorderStyleChildrenBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("border style with duplicate left border elements", (document, sheet) => {
                sheet.Cell(1, 1).Value("Duplicate border");
                sheet.Cell(1, 1).FillColor(global::OfficeIMO.OfficeColor.Parse("#ABCDEF"));
            }, (package, worksheetPart) => {
                Stylesheet stylesheet = package.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
                Cell cell = worksheetPart.Worksheet.Descendants<Cell>().Single();
                uint baseStyleIndex = cell.StyleIndex?.Value ?? 0U;
                CellFormat baseFormat = stylesheet.CellFormats!.Elements<CellFormat>().ElementAt((int)baseStyleIndex);
                var duplicateBorder = new Border(
                    new LeftBorder(new Color { Rgb = "FF123456" }) { Style = BorderStyleValues.Thin },
                    new LeftBorder(new Color { Rgb = "FF654321" }) { Style = BorderStyleValues.Medium });
                stylesheet.Borders!.Append(duplicateBorder);
                stylesheet.Borders.Count = (uint)stylesheet.Borders.Count();

                var duplicateBorderFormat = (CellFormat)baseFormat.CloneNode(true);
                duplicateBorderFormat.BorderId = stylesheet.Borders.Count!.Value - 1U;
                duplicateBorderFormat.ApplyBorder = true;
                stylesheet.CellFormats.Append(duplicateBorderFormat);
                stylesheet.CellFormats.Count = (uint)stylesheet.CellFormats.Count();
                cell.StyleIndex = stylesheet.CellFormats.Count!.Value - 1U;
                stylesheet.Save();
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksDuplicateCellFormatAlignmentChildrenBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("cell-format style with duplicate alignment elements", (document, sheet) => {
                sheet.Cell(1, 1).Value("Duplicate alignment");
                sheet.Cell(1, 1).FillColor(global::OfficeIMO.OfficeColor.Parse("#ABCDEF"));
            }, (package, worksheetPart) => {
                Stylesheet stylesheet = package.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
                Cell cell = worksheetPart.Worksheet.Descendants<Cell>().Single();
                uint baseStyleIndex = cell.StyleIndex?.Value ?? 0U;
                CellFormat baseFormat = stylesheet.CellFormats!.Elements<CellFormat>().ElementAt((int)baseStyleIndex);
                var duplicateAlignmentFormat = (CellFormat)baseFormat.CloneNode(true);
                duplicateAlignmentFormat.Append(
                    new Alignment { Horizontal = HorizontalAlignmentValues.Left },
                    new Alignment { Horizontal = HorizontalAlignmentValues.Right });
                duplicateAlignmentFormat.ApplyAlignment = true;
                stylesheet.CellFormats.Append(duplicateAlignmentFormat);
                stylesheet.CellFormats.Count = (uint)stylesheet.CellFormats.Count();
                cell.StyleIndex = stylesheet.CellFormats.Count!.Value - 1U;
                stylesheet.Save();
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksDuplicateCellFormatProtectionChildrenBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("cell-format style with duplicate protection elements", (document, sheet) => {
                sheet.Cell(1, 1).Value("Duplicate protection");
                sheet.Cell(1, 1).FillColor(global::OfficeIMO.OfficeColor.Parse("#ABCDEF"));
            }, (package, worksheetPart) => {
                Stylesheet stylesheet = package.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
                Cell cell = worksheetPart.Worksheet.Descendants<Cell>().Single();
                uint baseStyleIndex = cell.StyleIndex?.Value ?? 0U;
                CellFormat baseFormat = stylesheet.CellFormats!.Elements<CellFormat>().ElementAt((int)baseStyleIndex);
                var duplicateProtectionFormat = (CellFormat)baseFormat.CloneNode(true);
                duplicateProtectionFormat.Append(
                    new Protection { Locked = true },
                    new Protection { Locked = false });
                duplicateProtectionFormat.ApplyProtection = true;
                stylesheet.CellFormats.Append(duplicateProtectionFormat);
                stylesheet.CellFormats.Count = (uint)stylesheet.CellFormats.Count();
                cell.StyleIndex = stylesheet.CellFormats.Count!.Value - 1U;
                stylesheet.Save();
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksVolatileDependencyMetadataBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("volatile dependency metadata", (document, sheet) => {
                sheet.Cell(1, 1).Value("Volatile dependencies");
            }, (package, worksheetPart) => {
                package.WorkbookPart!.AddNewPart<VolatileDependenciesPart>();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksRevisionOrUserDataBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("revision or user data", (document, sheet) => {
                sheet.Cell(1, 1).Value("Revision tracking");
            }, (package, worksheetPart) => {
                package.WorkbookPart!.AddNewPart<WorkbookRevisionHeaderPart>();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksAttachedToolbarsBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("attached toolbars", (document, sheet) => {
                sheet.Cell(1, 1).Value("Attached toolbar");
            }, (package, worksheetPart) => {
                package.WorkbookPart!.AddNewPart<ExcelAttachedToolbarsPart>();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksDigitalSignatureOriginPartsBeforeWriting() {
            PreflightPackageEdits.AssertSignedSaveBlocked(sheet => {
                sheet.Cell(1, 1).Value("Signed workbook");
            }, package => {
                package.AddDigitalSignatureOriginPart();
                DigitalSignatureOriginPart originPart = package.DigitalSignatureOriginPart!;
                XmlSignaturePart signaturePart = originPart.AddNewPart<XmlSignaturePart>();
                using var stream = new MemoryStream(Encoding.UTF8.GetBytes(
                    "<Signature xmlns=\"http://www.w3.org/2000/09/xmldsig#\"><SignedInfo /></Signature>"));
                signaturePart.FeedData(stream);
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksDigitalSignatureApplicationPropertiesBeforeWriting() {
            PreflightPackageEdits.AssertSignedSaveBlocked(sheet => {
                sheet.Cell(1, 1).Value("Signed workbook metadata");
            }, package => {
                ExtendedFilePropertiesPart appPart = package.ExtendedFilePropertiesPart
                    ?? package.AddExtendedFilePropertiesPart();
                appPart.Properties ??= new DocumentFormat.OpenXml.ExtendedProperties.Properties();
                appPart.Properties.DigitalSignature = new DocumentFormat.OpenXml.ExtendedProperties.DigitalSignature();
                appPart.Properties.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksDirectWorksheetImagePartsBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("drawings, images, or charts", (document, sheet) => {
                sheet.Cell(1, 1).Value("Direct image relationship");
            }, (package, worksheetPart) => {
                ImagePart imagePart = worksheetPart.AddImagePart(ImagePartType.Png);
                using var stream = new MemoryStream(new byte[] { 0x89, 0x50, 0x4E, 0x47 });
                imagePart.FeedData(stream);
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksModel3DReferencesBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("drawings, images, or charts", (document, sheet) => {
                sheet.Cell(1, 1).Value("3D model relationship");
            }, (package, worksheetPart) => {
                worksheetPart.AddNewPart<Model3DReferenceRelationshipPart>();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksSingleCellTablesBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("tables", (document, sheet) => {
                sheet.Cell(1, 1).Value("Single-cell table");
            }, (package, worksheetPart) => {
                worksheetPart.AddNewPart<SingleCellTablePart>();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksWorksheetTablesBeforeWriting() {
            AssertNativeXlsSaveNotSupported("tables", (document, sheet) => {
                sheet.Cell(1, 1).Value("Name");
                sheet.Cell(2, 1).Value("Alpha");
                sheet.AddTable("A1:A2", hasHeaderRow: true, name: "NativeTable", OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2);
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksTableDefinitionPartsBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("tables", (document, sheet) => {
                sheet.Cell(1, 1).Value("Name");
                sheet.Cell(2, 1).Value("Alpha");
            }, (package, worksheetPart) => {
                TableDefinitionPart tablePart = worksheetPart.AddNewPart<TableDefinitionPart>("rIdTableDefinition");
                tablePart.Table = new Table {
                    Id = 1U,
                    Name = "NativeTable",
                    DisplayName = "NativeTable",
                    Reference = "A1:A2"
                };
                tablePart.Table.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksOversizedCustomNumberFormatsBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("custom number format lengths outside BIFF8 limits", (document, sheet) => {
                sheet.Cell(1, 1).Value(123.45d);
            }, (package, worksheetPart) => {
                WorkbookStylesPart stylesPart = package.WorkbookPart!.WorkbookStylesPart
                    ?? package.WorkbookPart!.AddNewPart<WorkbookStylesPart>();
                Stylesheet stylesheet = stylesPart.Stylesheet ??= new Stylesheet();
                stylesheet.NumberingFormats ??= new NumberingFormats();
                stylesheet.Fonts ??= new Fonts(new Font());
                stylesheet.Fills ??= new Fills(new Fill(new PatternFill { PatternType = PatternValues.None }));
                stylesheet.Borders ??= new Borders(new Border());
                stylesheet.CellStyleFormats ??= new CellStyleFormats(new CellFormat());
                stylesheet.CellFormats ??= new CellFormats(new CellFormat());

                const uint numberFormatId = 200U;
                stylesheet.NumberingFormats.Append(new NumberingFormat {
                    NumberFormatId = numberFormatId,
                    FormatCode = new string('0', 70000)
                });
                stylesheet.NumberingFormats.Count = (uint)stylesheet.NumberingFormats.Count();
                stylesheet.CellFormats.Append(new CellFormat {
                    NumberFormatId = numberFormatId,
                    ApplyNumberFormat = true
                });
                stylesheet.CellFormats.Count = (uint)stylesheet.CellFormats.Count();

                Cell cell = PreflightPackageEdits.Cell(worksheetPart, "A1");
                cell.StyleIndex = stylesheet.CellFormats.Count!.Value - 1U;
                stylesheet.Save();
                worksheetPart.Worksheet.Save();
            }, formatLimit: true);
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksNamedSheetViewsBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("named sheet views", (document, sheet) => {
                sheet.Cell(1, 1).Value("Named sheet view");
            }, (package, worksheetPart) => {
                worksheetPart.AddNewPart<NamedSheetViewsPart>();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksWorksheetSortMapsBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("worksheet sort maps", (document, sheet) => {
                sheet.Cell(1, 1).Value("Sort map");
            }, (package, worksheetPart) => {
                worksheetPart.AddNewPart<WorksheetSortMapPart>();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksWorksheetCustomPropertiesBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("worksheet custom properties", (document, sheet) => {
                sheet.Cell(1, 1).Value("Worksheet custom property");
            }, (package, worksheetPart) => {
                worksheetPart.AddNewPart<CustomPropertyPart>("application/vnd.openxmlformats-officedocument.spreadsheetml.customProperty+xml");
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksInlinePhoneticTextCellsBeforeWriting() {
            AssertNativeXlsSaveNotSupported("phonetic cell text", (document, sheet) => {
                sheet.Cell(1, 1).Value("Inline phonetic text");
                ExcelGridCell cell = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData())
                    .Single(item => string.Equals(item.Reference, "A1", StringComparison.OrdinalIgnoreCase));
                cell.ValueType = ExcelCellValueType.InlineString;
                cell.ValueText = null;
                cell.InlineString = default;
                cell.InlineString = ExcelGridMarkup.Parse(new InlineString(
                    new Text("Displayed"),
                    new PhoneticProperties { FontId = 0U }).OuterXml);
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksSharedStringPhoneticTextCellsBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("phonetic cell text", (document, sheet) => {
                sheet.Cell(1, 1).Value("Shared phonetic text");
            }, (package, worksheetPart) => {
                SharedStringTablePart sharedStringPart = package.WorkbookPart!.SharedStringTablePart
                    ?? package.WorkbookPart!.AddNewPart<SharedStringTablePart>();
                sharedStringPart.SharedStringTable = new SharedStringTable(
                    new SharedStringItem(
                        new Text("Displayed"),
                        new PhoneticProperties { FontId = 0U }));
                sharedStringPart.SharedStringTable.Save();

                Cell cell = PreflightPackageEdits.Cell(worksheetPart, "A1");
                cell.RemoveAllChildren<InlineString>();
                cell.DataType = CellValues.SharedString;
                cell.CellValue = new CellValue("0");
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksOversizedCellTextBeforeWriting() {
            AssertNativeXlsSaveNotSupported("cell text lengths outside BIFF8 limits", (document, sheet) => {
                sheet.Cell(1, 1).Value("Oversized text");
                ExcelGridCell cell = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData())
                    .Single(item => string.Equals(item.Reference, "A1", StringComparison.OrdinalIgnoreCase));
                cell.ValueType = ExcelCellValueType.InlineString;
                cell.ValueText = null;
                cell.InlineString = default;
                cell.InlineString = ExcelGridMarkup.Parse(new InlineString(new Text(new string('T', 32768))).OuterXml);
            }, formatLimit: true);
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksOversizedCachedFormulaTextBeforeWriting() {
            AssertNativeXlsSaveNotSupported("cached formula text lengths outside BIFF8 limits", (document, sheet) => {
                sheet.Cell(1, 1).Value("Formula text");
                ExcelGridCell cell = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData())
                    .Single(item => string.Equals(item.Reference, "A1", StringComparison.OrdinalIgnoreCase));
                cell.ValueType = ExcelCellValueType.String;
                cell.CellFormula = new ExcelGridFormula("1");
                cell.ValueText = null;
                cell.InlineString = default;
                cell.ValueText = new string('F', 32768);
            }, formatLimit: true);
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksOversizedHyperlinkPayloadsBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("hyperlink payload lengths outside BIFF8 limits", (document, sheet) => {
                sheet.Cell(1, 1).Value("Oversized internal link");
            }, (package, worksheetPart) => {
                Hyperlinks hyperlinks = worksheetPart.Worksheet.Elements<Hyperlinks>().FirstOrDefault()
                    ?? worksheetPart.Worksheet.AppendChild(new Hyperlinks());
                hyperlinks.Append(new Hyperlink {
                    Reference = "A1",
                    Display = "Long jump",
                    Location = new string('A', 40000)
                });
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksOversizedHyperlinkTooltipsBeforeWriting() {
            AssertNativeXlsSaveNotSupported("hyperlink tooltips outside BIFF8 limits", (document, sheet) => {
                sheet.Cell(1, 1).Value("Oversized tooltip");
                sheet.AddExternalHyperlinkReference("A1", "https://officeimo.net/legacy-xls", style: false, tooltip: new string('T', 256));
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksHyperlinkCollectionMetadataBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("hyperlink collection metadata", (document, sheet) => {
                sheet.Cell(1, 1).Value("Hyperlink metadata");
            }, (package, worksheetPart) => {
                Hyperlinks hyperlinks = worksheetPart.Worksheet.Elements<Hyperlinks>().FirstOrDefault()
                    ?? worksheetPart.Worksheet.AppendChild(new Hyperlinks());
                hyperlinks.SetAttribute(new OpenXmlAttribute("customMetadata", string.Empty, "present"));
                hyperlinks.Append(new Hyperlink {
                    Reference = "A1",
                    Location = "Sheet1!A1"
                });
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksHyperlinkUnsupportedMetadataBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("hyperlink metadata", (document, sheet) => {
                sheet.Cell(1, 1).Value("Hyperlink metadata");
            }, (package, worksheetPart) => {
                Hyperlinks hyperlinks = worksheetPart.Worksheet.Elements<Hyperlinks>().FirstOrDefault()
                    ?? worksheetPart.Worksheet.AppendChild(new Hyperlinks());
                var hyperlink = new Hyperlink {
                    Reference = "A1",
                    Location = "Sheet1!A1"
                };
                hyperlink.SetAttribute(new OpenXmlAttribute("customMetadata", string.Empty, "present"));
                hyperlinks.Append(hyperlink);
                worksheetPart.Worksheet.Save();
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksUnreadableImagesBeforeWriting() {
            AssertNativeXlsSaveNotSupported("the image format of the picture 'Broken'", (document, sheet) => {
                sheet.Cell(1, 1).Value("Worksheet image");
                sheet.AddImage(2, 1, new byte[] { 0x01, 0x02, 0x03, 0x04 }, new OfficeIMO.Excel.ExcelImageOptions {
                    ContentType = "image/png",
                    Name = "Broken",
                    Width = OfficeIMO.OfficeLength.Pixels(24),
                    Height = OfficeIMO.OfficeLength.Pixels(16)
                });
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksChartsBeforeWriting() {
            AssertNativeXlsSaveNotSupported("drawings, images, or charts", (document, sheet) => {
                sheet.Cell(1, 1).Value("Month");
                sheet.Cell(1, 2).Value("Value");
                sheet.Cell(2, 1).Value("Jan");
                sheet.Cell(2, 2).Value(10d);
                sheet.Cell(3, 1).Value("Feb");
                sheet.Cell(3, 2).Value(15d);
                sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B3", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, HasHeaders = true, Title = "Chart" });
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksNonCommentVmlShapesBeforeWriting() {
            PreflightPackageEdits.AssertSaveNotSupported("legacy VML drawings or shapes", (document, sheet) => {
                sheet.Cell(1, 1).Value("Comment plus shape");
                sheet.SetLegacyComment(1, 1, "Supported comment", "Reviewer", visible: false, anchor: null);
            }, (package, worksheetPart) => {
                AddVmlDrawing(worksheetPart, "Button", row: 1, column: 0);
            });
        }

        private static void PrepareAutoFilterColumn(ExcelSheet sheet) {
            sheet.Cell(1, 1).Value("Name");
            sheet.Cell(2, 1).Value("Alpha");
            sheet.Cell(3, 1).Value("Beta");
            sheet.Cell(4, 1).Value("Gamma");
            sheet.Range("A1:A4").AutoFilter();
        }

        private static void AppendAutoFilterColumn(WorksheetPart worksheetPart, OpenXmlElement criteria) {
            AutoFilter autoFilter = Assert.Single(worksheetPart.Worksheet.Elements<AutoFilter>());
            autoFilter.Append(new FilterColumn(criteria) {
                ColumnId = 0U
            });
            worksheetPart.Worksheet.Save();
        }

        private static void PrepareDataValidation(ExcelSheet sheet) {
            sheet.Cell(1, 1).Value("Amount");
            sheet.Cell(2, 1).Value(5d);
        }

        private static void AppendDataValidation(WorksheetPart worksheetPart, DataValidation validation) {
            worksheetPart.Worksheet.Append(new DataValidations(validation) { Count = 1U });
            worksheetPart.Worksheet.Save();
        }

        private static void AddVmlDrawing(WorksheetPart worksheetPart, string objectType, int row, int column) {
            VmlDrawingPart vmlPart = worksheetPart.AddNewPart<VmlDrawingPart>();
            string relationshipId = worksheetPart.GetIdOfPart(vmlPart);
            string vml = $@"<xml xmlns:v=""urn:schemas-microsoft-com:vml"" xmlns:x=""urn:schemas-microsoft-com:office:excel"">
<v:shape id=""_x0000_s1025"" type=""#_x0000_t201"" style=""position:absolute;margin-left:0;margin-top:0;width:80pt;height:20pt;z-index:1"">
<x:ClientData ObjectType=""{objectType}""><x:Row>{row}</x:Row><x:Column>{column}</x:Column></x:ClientData>
</v:shape>
</xml>";
            using (var stream = new MemoryStream(Encoding.UTF8.GetBytes(vml))) {
                vmlPart.FeedData(stream);
            }

            worksheetPart.Worksheet!.Append(new LegacyDrawing { Id = relationshipId });
            worksheetPart.Worksheet.Save();
        }

        private static void SetCommentVmlLineColor(WorksheetPart worksheetPart, string color) {
            MutateCommentVmlShape(worksheetPart, shape => {
                XNamespace v = "urn:schemas-microsoft-com:vml";
                shape.SetAttributeValue("strokecolor", color);
                XElement? stroke = shape.Element(v + "stroke");
                if (stroke == null) {
                    stroke = new XElement(v + "stroke");
                    shape.AddFirst(stroke);
                }

                stroke.SetAttributeValue("color", color);
            });
        }

        private static void SetCommentVmlShadowColor(WorksheetPart worksheetPart, string color) {
            MutateCommentVmlShape(worksheetPart, shape => {
                XNamespace v = "urn:schemas-microsoft-com:vml";
                XElement? shadow = shape.Element(v + "shadow");
                if (shadow == null) {
                    shadow = new XElement(v + "shadow");
                    shape.AddFirst(shadow);
                }

                shadow.SetAttributeValue("on", "t");
                shadow.SetAttributeValue("color", color);
                shadow.SetAttributeValue("obscured", "t");
            });
        }

        private static void SetCommentVmlTextboxStyle(WorksheetPart worksheetPart, string style) {
            MutateCommentVmlShape(worksheetPart, shape => {
                XNamespace v = "urn:schemas-microsoft-com:vml";
                XElement? textbox = shape.Element(v + "textbox");
                if (textbox == null) {
                    textbox = new XElement(v + "textbox");
                    shape.Add(textbox);
                }

                textbox.SetAttributeValue("style", style);
            });
        }

        private static void AddCommentVmlClientDataElement(WorksheetPart worksheetPart, string localName, string value) {
            MutateCommentVmlShape(worksheetPart, shape => {
                XNamespace x = "urn:schemas-microsoft-com:office:excel";
                XElement clientData = shape.Element(x + "ClientData")!;
                clientData.Add(new XElement(x + localName, value));
            });
        }

        private static void SetCommentVmlShapeStyle(WorksheetPart worksheetPart, string style) {
            MutateCommentVmlShape(worksheetPart, shape => {
                shape.SetAttributeValue("style", style);
            });
        }

        private static void SetCommentVmlPathConnectType(WorksheetPart worksheetPart, string connectType) {
            MutateCommentVmlShape(worksheetPart, shape => {
                XNamespace v = "urn:schemas-microsoft-com:vml";
                XElement? path = shape.Element(v + "path");
                if (path == null) {
                    path = new XElement(v + "path");
                    shape.AddFirst(path);
                }

                path.SetAttributeValue(XName.Get("connecttype", "urn:schemas-microsoft-com:office:office"), connectType);
            });
        }

        private static void SetCommentVmlFillColor(WorksheetPart worksheetPart, string color) {
            MutateCommentVmlShape(worksheetPart, shape => {
                XNamespace v = "urn:schemas-microsoft-com:vml";
                shape.SetAttributeValue("fillcolor", color);
                XElement? fill = shape.Element(v + "fill");
                if (fill == null) {
                    fill = new XElement(v + "fill");
                    shape.AddFirst(fill);
                }

                fill.SetAttributeValue("color2", color);
            });
        }

        private static void MutateCommentVmlShape(WorksheetPart worksheetPart, Action<XElement> mutate) {
            VmlDrawingPart vmlPart = Assert.Single(worksheetPart.VmlDrawingParts);
            XNamespace v = "urn:schemas-microsoft-com:vml";
            XDocument document;
            using (Stream stream = vmlPart.GetStream(FileMode.Open, FileAccess.Read)) {
                document = XDocument.Load(stream, LoadOptions.PreserveWhitespace);
            }

            XElement shape = Assert.Single(document.Descendants(v + "shape"));
            mutate(shape);
            using (Stream stream = vmlPart.GetStream(FileMode.Create, FileAccess.Write)) {
                document.Save(stream);
            }
        }

        private static void AddMediaDataReference(SpreadsheetDocument package, OpenXmlPartContainer container) {
            MediaDataPart mediaDataPart = package.CreateMediaDataPart(MediaDataPartType.Mp3);
            using (var stream = new MemoryStream(new byte[] { 0x49, 0x44, 0x33, 0x03 })) {
                mediaDataPart.FeedData(stream);
            }

            MethodInfo? addRelationshipDefinition = null;
            foreach (MethodInfo method in typeof(OpenXmlPartContainer).GetMethods(BindingFlags.Instance | BindingFlags.NonPublic)) {
                ParameterInfo[] parameters = method.GetParameters();
                if (method.Name == "AddDataPartReferenceRelationship"
                    && method.ContainsGenericParameters
                    && parameters.Length == 1
                    && parameters[0].ParameterType == typeof(MediaDataPart)) {
                    addRelationshipDefinition = method;
                    break;
                }
            }

            Assert.NotNull(addRelationshipDefinition);
            MethodInfo addRelationship = addRelationshipDefinition!.MakeGenericMethod(typeof(AudioReferenceRelationship));
            addRelationship!.Invoke(container, new object[] { mediaDataPart });
            Assert.NotEmpty(container.DataPartReferenceRelationships);
        }
    }

    /// <summary>Saves a workbook, edits the saved package with the Open XML SDK and runs the native XLS save on the reloaded copy.</summary>
    file static class PreflightPackageEdits {
        internal static WorksheetPart Worksheet(SpreadsheetDocument package, string sheetName) {
            Sheet sheet = package.WorkbookPart!.Workbook.Sheets!.Elements<Sheet>().First(candidate => candidate.Name?.Value == sheetName);
            return (WorksheetPart)package.WorkbookPart.GetPartById(sheet.Id!.Value!);
        }

        internal static Cell Cell(WorksheetPart worksheetPart, string reference) =>
            worksheetPart.Worksheet.Descendants<Cell>().Single(cell => string.Equals(cell.CellReference?.Value, reference, StringComparison.OrdinalIgnoreCase));

        /// <param name="formatLimit">True when no valid .xls file can hold the content (a BIFF8 size limit), so the save throws <see cref="NotSupportedException"/> under any loss policy.</param>
        internal static void AssertSaveNotSupported(string expectedMessagePart, Action<ExcelDocument, ExcelSheet> configure, Action<SpreadsheetDocument, WorksheetPart> edit,
            bool formatLimit = false) {
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");
            try {
                using ExcelDocument document = Load(configure, edit);
                Exception exception = formatLimit
                    ? Assert.Throws<NotSupportedException>(() => document.Save(xlsOutputPath))
                    : Assert.Throws<OfficeConversionException>(() => document.Save(xlsOutputPath));
                Assert.True(
                    exception.Message.Contains(expectedMessagePart, StringComparison.OrdinalIgnoreCase),
                    exception.Message);
                Assert.False(File.Exists(xlsOutputPath));
            } finally {
                if (File.Exists(xlsOutputPath)) File.Delete(xlsOutputPath);
            }
        }

        internal static void AssertSignedSaveBlocked(Action<ExcelSheet> configure, Action<SpreadsheetDocument> edit) {
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");
            try {
                using ExcelDocument document = Load((_, sheet) => configure(sheet), (package, _) => edit(package), "Signed");
                ExcelSignedWorkbookMutationException exception = Assert.Throws<ExcelSignedWorkbookMutationException>(() =>
                    document.Save(xlsOutputPath));
                Assert.True(exception.SignatureInfo.HasSignatures);
                Assert.False(File.Exists(xlsOutputPath));
            } finally {
                if (File.Exists(xlsOutputPath)) File.Delete(xlsOutputPath);
            }
        }

        private static ExcelDocument Load(Action<ExcelDocument, ExcelSheet> configure, Action<SpreadsheetDocument, WorksheetPart> edit, string sheetName = "Unsupported") {
            using ExcelDocument source = ExcelDocument.Create();
            ExcelSheet sheet = source.AddSheet(sheetName);
            configure(source, sheet);
            return SdkPackageSnapshot.EditAndLoad(source, package => edit(package, Worksheet(package, sheetName)));
        }
    }
}
