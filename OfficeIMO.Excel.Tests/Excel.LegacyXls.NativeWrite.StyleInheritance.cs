using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using OfficeIMO.Excel.LegacyXls;
using OfficeIMO.Excel.LegacyXls.Model;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void LegacyXls_NativeSave_InheritsSparseCellFormatFromParentStyleFormat() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument created = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = created.AddSheet("StyleParent");
                    sheet.Cell(1, 1).SetValue(45291d);

                    uint childFormatIndex = 0;
                    using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(created, package => {
                        WorkbookStylesPart stylesPart = package.WorkbookPart!.WorkbookStylesPart ?? package.WorkbookPart!.AddNewPart<WorkbookStylesPart>();
                        Stylesheet stylesheet = stylesPart.Stylesheet ??= new Stylesheet();
                        EnsureLegacyXlsNativeWriteStyleCollections(stylesheet);

                        stylesheet.Fonts!.Append(new Font(new Bold(), new FontName { Val = "Arial" }));
                        stylesheet.Fonts.Count = (uint)stylesheet.Fonts.Count();
                        uint parentFontId = stylesheet.Fonts.Count!.Value - 1;

                        stylesheet.Fills!.Append(new Fill(new PatternFill {
                            PatternType = PatternValues.Solid,
                            ForegroundColor = new ForegroundColor { Rgb = "FFABCDEF" },
                            BackgroundColor = new BackgroundColor { Indexed = 64U }
                        }));
                        stylesheet.Fills.Count = (uint)stylesheet.Fills.Count();
                        uint parentFillId = stylesheet.Fills.Count!.Value - 1;

                        stylesheet.Borders!.Append(new Border(
                            new LeftBorder(new Color { Rgb = "FF336699" }) { Style = BorderStyleValues.Thin },
                            new RightBorder(),
                            new TopBorder(),
                            new BottomBorder()));
                        stylesheet.Borders.Count = (uint)stylesheet.Borders.Count();
                        uint parentBorderId = stylesheet.Borders.Count!.Value - 1;

                        uint parentFormatId = stylesheet.CellStyleFormats!.Count?.Value ?? (uint)stylesheet.CellStyleFormats.Count();
                        stylesheet.CellStyleFormats.Append(new CellFormat {
                            NumberFormatId = 14U,
                            FontId = parentFontId,
                            FillId = parentFillId,
                            BorderId = parentBorderId,
                            ApplyNumberFormat = true,
                            ApplyFont = true,
                            ApplyFill = true,
                            ApplyBorder = true,
                            ApplyAlignment = true,
                            ApplyProtection = true,
                            QuotePrefix = true,
                            Alignment = new Alignment {
                                Horizontal = HorizontalAlignmentValues.Center,
                                WrapText = true
                            },
                            Protection = new Protection {
                                Locked = false,
                                Hidden = true
                            }
                        });
                        stylesheet.CellStyleFormats.Count = (uint)stylesheet.CellStyleFormats.Count();

                        stylesheet.CellFormats!.Append(new CellFormat {
                            FormatId = parentFormatId
                        });
                        stylesheet.CellFormats.Count = (uint)stylesheet.CellFormats.Count();
                        childFormatIndex = stylesheet.CellFormats.Count!.Value - 1;

                        stylesheet.Save();
                    });
                    sheet = document.Sheets[0];
                    ExcelGridCell openXmlCell = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData()).Single();
                    openXmlCell.StyleIndex = childFormatIndex;

                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                LegacyXlsWorkbook workbook = result.Workbook;
                LegacyXlsWorksheet worksheet = Assert.Single(workbook.Worksheets);
                LegacyXlsCell cell = Assert.Single(worksheet.Cells, item => item.Row == 1 && item.Column == 1);
                LegacyXlsCellFormat cellFormat = workbook.CellFormats[cell.StyleIndex];

                Assert.Equal((ushort)14, cellFormat.NumberFormatId);
                Assert.True(cellFormat.ApplyNumberFormat);
                Assert.True(cellFormat.ApplyFont);
                Assert.True(GetLegacyFont(workbook, cellFormat.FontIndex).Bold);
                Assert.True(cellFormat.ApplyFill);
                Assert.Equal((byte)1, cellFormat.FillPattern);
                Assert.True(workbook.TryResolveColor(cellFormat.FillForegroundColorIndex, out string? fillColor));
                Assert.Equal("FFABCDEF", fillColor);
                Assert.True(cellFormat.ApplyBorder);
                Assert.NotNull(cellFormat.Border);
                Assert.True(workbook.TryResolveColor(cellFormat.Border!.LeftColorIndex, out string? borderColor));
                Assert.Equal("FF336699", borderColor);
                Assert.True(cellFormat.ApplyAlignment);
                Assert.Equal((byte)2, cellFormat.HorizontalAlignment);
                Assert.True(cellFormat.WrapText);
                Assert.True(cellFormat.ApplyProtection);
                Assert.False(cellFormat.Locked);
                Assert.True(cellFormat.FormulaHidden);
                Assert.True(cellFormat.QuotePrefix);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesStyledBlankCells() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument created = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = created.AddSheet("StyledBlank");
                    sheet.Cell(2, 2).SetValue("temporary");

                    uint blankStyleIndex = 0;
                    using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(created, package => {
                        WorkbookStylesPart stylesPart = package.WorkbookPart!.WorkbookStylesPart ?? package.WorkbookPart!.AddNewPart<WorkbookStylesPart>();
                        Stylesheet stylesheet = stylesPart.Stylesheet ??= new Stylesheet();
                        EnsureLegacyXlsNativeWriteStyleCollections(stylesheet);

                        stylesheet.Fills!.Append(new Fill(new PatternFill {
                            PatternType = PatternValues.Solid,
                            ForegroundColor = new ForegroundColor { Rgb = "FF00AA88" },
                            BackgroundColor = new BackgroundColor { Indexed = 64U }
                        }));
                        stylesheet.Fills.Count = (uint)stylesheet.Fills.Count();
                        uint fillId = stylesheet.Fills.Count!.Value - 1;

                        stylesheet.CellFormats!.Append(new CellFormat {
                            FillId = fillId,
                            ApplyFill = true
                        });
                        stylesheet.CellFormats.Count = (uint)stylesheet.CellFormats.Count();
                        blankStyleIndex = stylesheet.CellFormats.Count!.Value - 1;

                        stylesheet.Save();
                    });
                    sheet = document.Sheets[0];
                    ExcelGridCell blankCell = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData())
                        .Single(cell => string.Equals(cell.Reference, "B2", StringComparison.OrdinalIgnoreCase));
                    blankCell.StyleIndex = blankStyleIndex;
                    blankCell.ValueType = null;
                    blankCell.ValueText = null;
                    blankCell.InlineString = default;
                    blankCell.CellFormula = null;

                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                LegacyXlsWorksheet worksheet = Assert.Single(result.Workbook.Worksheets);
                LegacyXlsCell blank = Assert.Single(worksheet.Cells, cell => cell.Row == 2 && cell.Column == 2);
                Assert.Equal(LegacyXlsCellValueKind.Blank, blank.Kind);
                Assert.Null(blank.Value);

                LegacyXlsCellFormat cellFormat = result.Workbook.CellFormats[blank.StyleIndex];
                Assert.True(cellFormat.ApplyFill);
                Assert.Equal((byte)1, cellFormat.FillPattern);
                Assert.True(result.Workbook.TryResolveColor(cellFormat.FillForegroundColorIndex, out string? fillColor));
                Assert.Equal("FF00AA88", fillColor);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_PreservesStyledEmptyStringCells() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument created = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = created.AddSheet("EmptyString");
                    sheet.Cell(2, 2).SetValue("temporary");

                    uint blankStyleIndex = 0;
                    using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(created, package => {
                        WorkbookStylesPart stylesPart = package.WorkbookPart!.WorkbookStylesPart ?? package.WorkbookPart!.AddNewPart<WorkbookStylesPart>();
                        Stylesheet stylesheet = stylesPart.Stylesheet ??= new Stylesheet();
                        EnsureLegacyXlsNativeWriteStyleCollections(stylesheet);

                        stylesheet.Fills!.Append(new Fill(new PatternFill {
                            PatternType = PatternValues.Solid,
                            ForegroundColor = new ForegroundColor { Rgb = "FFAA5500" },
                            BackgroundColor = new BackgroundColor { Indexed = 64U }
                        }));
                        stylesheet.Fills.Count = (uint)stylesheet.Fills.Count();
                        uint fillId = stylesheet.Fills.Count!.Value - 1;

                        stylesheet.CellFormats!.Append(new CellFormat {
                            FillId = fillId,
                            ApplyFill = true
                        });
                        stylesheet.CellFormats.Count = (uint)stylesheet.CellFormats.Count();
                        blankStyleIndex = stylesheet.CellFormats.Count!.Value - 1;

                        stylesheet.Save();
                    });
                    sheet = document.Sheets[0];
                    ExcelGridCell blankCell = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData())
                        .Single(cell => string.Equals(cell.Reference, "B2", StringComparison.OrdinalIgnoreCase));
                    blankCell.StyleIndex = blankStyleIndex;
                    blankCell.ValueType = ExcelCellValueType.InlineString;
                    blankCell.ValueText = null;
                    blankCell.InlineString = default;
                    blankCell.CellFormula = null;
                    blankCell.InlineString = ExcelGridMarkup.Parse(new InlineString(new Text(string.Empty)).OuterXml);

                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                LegacyXlsWorksheet worksheet = Assert.Single(result.Workbook.Worksheets);
                LegacyXlsCell emptyText = Assert.Single(worksheet.Cells, cell => cell.Row == 2 && cell.Column == 2);
                Assert.Equal(LegacyXlsCellValueKind.Text, emptyText.Kind);
                Assert.Equal(string.Empty, emptyText.Value);

                LegacyXlsCellFormat cellFormat = result.Workbook.CellFormats[emptyText.StyleIndex];
                Assert.True(cellFormat.ApplyFill);
                Assert.Equal((byte)1, cellFormat.FillPattern);
                Assert.True(result.Workbook.TryResolveColor(cellFormat.FillForegroundColorIndex, out string? fillColor));
                Assert.Equal("FFAA5500", fillColor);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        private static void EnsureLegacyXlsNativeWriteStyleCollections(Stylesheet stylesheet) {
            stylesheet.Fonts ??= new Fonts(new Font());
            stylesheet.Fills ??= new Fills(new Fill(new PatternFill { PatternType = PatternValues.None }));
            stylesheet.Borders ??= new Borders(new Border());
            stylesheet.CellStyleFormats ??= new CellStyleFormats(new CellFormat());
            stylesheet.CellFormats ??= new CellFormats(new CellFormat());

            if (!stylesheet.CellStyleFormats.Elements<CellFormat>().Any()) {
                stylesheet.CellStyleFormats.Append(new CellFormat());
            }
        }
    }
}
