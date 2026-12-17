using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel;
using OfficeIMO.Excel.LegacyXls;
using OfficeIMO.Excel.LegacyXls.Model;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void LegacyXls_NativeSave_WritesInlineRichTextCells() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("Rich Cells");
                    sheet.Cell(1, 1).RichText(
                        new ExcelRichTextRun("Inline ") {
                            Bold = true,
                            Color = global::OfficeIMO.OfficeColor.Parse("#123456"),
                            FontFamily = "Consolas",
                            FontSize = global::OfficeIMO.OfficeLength.Points(13D)
                        },
                        new ExcelRichTextRun("cell") {
                            Italic = true,
                            Underline = true,
                            FontFamily = "Arial",
                            FontSize = global::OfficeIMO.OfficeLength.Points(11D)
                        });

                    document.Save(xlsOutputPath);
                }

                LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                LegacyXlsWorksheet legacySheet = Assert.Single(result.Workbook.Worksheets);
                LegacyXlsCell legacyCell = Assert.Single(legacySheet.Cells);
                Assert.Equal("Inline cell", legacyCell.Value);
                Assert.Equal(2, legacyCell.TextFormattingRuns.Count);

                IReadOnlyList<ExcelRichTextRun> projectedRuns = result.Document.Sheets[0].Cell(1, 1).GetRichText();
                Assert.Equal(2, projectedRuns.Count);
                AssertRichTextRun(projectedRuns[0], "Inline ", bold: true, italic: false, underline: false, "FF123456", "Consolas", 13D);
                Assert.Equal(OfficeTextDecorationStyle.None, projectedRuns[0].UnderlineStyle);
                AssertRichTextRun(projectedRuns[1], "cell", bold: false, italic: true, underline: true, null, "Arial", 11D);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesRichTextCellFontFamilyAndCharset() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("Rich Font Bytes");
                    sheet.Cell(1, 1).RichText(new ExcelRichTextRun("Run font bytes") {
                        FontFamily = "Arial",
                        FontFamilyClassification = 2,
                        FontCharacterSet = 238
                    });

                    document.Save(xlsOutputPath);
                }

                LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                LegacyXlsWorksheet legacySheet = Assert.Single(result.Workbook.Worksheets);
                LegacyXlsCell legacyCell = Assert.Single(legacySheet.Cells);
                LegacyXlsTextFormattingRun formattingRun = Assert.Single(legacyCell.TextFormattingRuns);
                LegacyXlsFont font = GetLegacyFont(result.Workbook, formattingRun.FontIndex);
                Assert.Equal("Arial", font.Name);
                Assert.Equal((byte)2, font.Family);
                Assert.Equal((byte)238, font.CharacterSet);

                ExcelRichTextRun projectedRun = Assert.Single(result.Document.Sheets[0].Cell(1, 1).GetRichText());
                Assert.Equal((byte)2, projectedRun.FontFamilyClassification);
                Assert.Equal((byte)238, projectedRun.FontCharacterSet);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesRichTextCellVerticalTextAlignment() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("Rich Escapement");
                    sheet.Cell(1, 1).RichText(new ExcelRichTextRun("Raised") {
                        FontFamily = "Arial",
                        Baseline = OfficeTextBaseline.Superscript
                    });

                    document.Save(xlsOutputPath);
                }

                LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                LegacyXlsWorksheet legacySheet = Assert.Single(result.Workbook.Worksheets);
                LegacyXlsCell legacyCell = Assert.Single(legacySheet.Cells);
                LegacyXlsTextFormattingRun formattingRun = Assert.Single(legacyCell.TextFormattingRuns);
                LegacyXlsFont font = GetLegacyFont(result.Workbook, formattingRun.FontIndex);
                Assert.Equal("Arial", font.Name);
                Assert.Equal(LegacyXlsFontEscapement.Superscript, font.Escapement);

                ExcelRichTextRun projectedRun = Assert.Single(result.Document.Sheets[0].Cell(1, 1).GetRichText());
                Assert.Equal(OfficeTextBaseline.Superscript, projectedRun.Baseline);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesRichTextCellFontOptionFlags() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("Rich Font Flags");
                    sheet.Cell(1, 1).RichText(new ExcelRichTextRun("Run flags") {
                        FontFamily = "Arial",
                        Outline = true,
                        Shadow = true,
                        Condense = true,
                        Extend = true
                    });

                    document.Save(xlsOutputPath);
                }

                LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                LegacyXlsWorksheet legacySheet = Assert.Single(result.Workbook.Worksheets);
                LegacyXlsCell legacyCell = Assert.Single(legacySheet.Cells);
                LegacyXlsTextFormattingRun formattingRun = Assert.Single(legacyCell.TextFormattingRuns);
                LegacyXlsFont font = GetLegacyFont(result.Workbook, formattingRun.FontIndex);
                Assert.Equal("Arial", font.Name);
                Assert.True(font.Outline);
                Assert.True(font.Shadow);
                Assert.True(font.Condense);
                Assert.True(font.Extend);

                ExcelRichTextRun projectedRun = Assert.Single(result.Document.Sheets[0].Cell(1, 1).GetRichText());
                Assert.True(projectedRun.Outline);
                Assert.True(projectedRun.Shadow);
                Assert.True(projectedRun.Condense);
                Assert.True(projectedRun.Extend);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesRichTextCellUnderlineStyle() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("Rich Underline");
                    sheet.Cell(1, 1).RichText(new ExcelRichTextRun("Accounting") {
                        FontFamily = "Arial",
                        UnderlineStyle = OfficeTextDecorationStyle.SingleAccounting
                    });

                    document.Save(xlsOutputPath);
                }

                LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                LegacyXlsWorksheet legacySheet = Assert.Single(result.Workbook.Worksheets);
                LegacyXlsCell legacyCell = Assert.Single(legacySheet.Cells);
                LegacyXlsTextFormattingRun formattingRun = Assert.Single(legacyCell.TextFormattingRuns);
                LegacyXlsFont font = GetLegacyFont(result.Workbook, formattingRun.FontIndex);
                Assert.Equal("Arial", font.Name);
                Assert.Equal((byte)0x21, font.UnderlineStyle);

                ExcelRichTextRun projectedRun = Assert.Single(result.Document.Sheets[0].Cell(1, 1).GetRichText());
                Assert.Equal(OfficeTextDecorationStyle.SingleAccounting, projectedRun.UnderlineStyle);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesSharedStringRichTextCells() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument created = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = created.AddSheet("Shared Rich Cells");
                    sheet.Cell(1, 1).Value("Shared rich text");

                    using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(created, package => {
                        SharedStringTablePart sharedStringPart = package.WorkbookPart!.SharedStringTablePart
                            ?? package.WorkbookPart!.AddNewPart<SharedStringTablePart>();
                        sharedStringPart.SharedStringTable = new SharedStringTable(
                            new SharedStringItem(
                                new Run(
                                    new RunProperties(
                                        new Italic(),
                                        new Color { Rgb = "FF654321" },
                                        new RunFont { Val = "Calibri" },
                                        new FontSize { Val = 12D }),
                                    new Text("Shared ")),
                                new Run(
                                    new RunProperties(new Bold()),
                                    new Text("cell"))));
                        sharedStringPart.SharedStringTable.Save();
                    });
                    sheet = document.Sheets[0];
                    ExcelGridCell cell = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData())
                        .Single(item => string.Equals(item.Reference, "A1", StringComparison.OrdinalIgnoreCase));
                    cell.ValueType = ExcelCellValueType.SharedString;
                    cell.ValueText = null;
                    cell.InlineString = default;
                    cell.ValueText = "0";

                    document.Save(xlsOutputPath);
                }

                LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                LegacyXlsWorksheet legacySheet = Assert.Single(result.Workbook.Worksheets);
                LegacyXlsCell legacyCell = Assert.Single(legacySheet.Cells);
                Assert.Equal("Shared cell", legacyCell.Value);
                Assert.Equal(2, legacyCell.TextFormattingRuns.Count);

                IReadOnlyList<ExcelRichTextRun> projectedRuns = result.Document.Sheets[0].Cell(1, 1).GetRichText();
                Assert.Equal(2, projectedRuns.Count);
                AssertRichTextRun(projectedRuns[0], "Shared ", bold: false, italic: true, underline: false, "FF654321", "Calibri", 12D);
                AssertRichTextRun(projectedRuns[1], "cell", bold: true, italic: false, underline: false, null, "Calibri", 11D);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksDuplicateRichTextFontPropertiesBeforeWriting() {
            AssertNativeXlsSaveNotSupported("rich-text font properties with duplicate font name elements", (document, sheet) => {
                sheet.Cell(1, 1).RichText(new ExcelRichTextRun("Duplicate font") {
                    FontFamily = "Arial"
                });

                const int ns = OfficeXmlNamespaces.SpreadsheetML;
                var properties = sheet.TryGetExistingCell(1, 1)!.InlineString.Child(ns, "r").Child(ns, "rPr");
                properties.Append(properties.CreateElement(ns, "rFont")).SetAttribute("val", "Calibri");
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksUnsupportedRichTextRunMetadataBeforeWriting() {
            AssertNativeXlsSaveNotSupported("rich-text cell run metadata", (document, sheet) => {
                sheet.Cell(1, 1).RichText(new ExcelRichTextRun("Run metadata") {
                    FontFamily = "Arial"
                });

                var run = sheet.TryGetExistingCell(1, 1)!.InlineString.Child(OfficeXmlNamespaces.SpreadsheetML, "r");
                run.SetAttribute("customMetadata", "present");
            });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksUnsupportedRichTextRunPropertyMetadataBeforeWriting() {
            AssertNativeXlsSaveNotSupported("rich-text font properties with unsupported metadata", (document, sheet) => {
                sheet.Cell(1, 1).RichText(new ExcelRichTextRun("Run property metadata") {
                    FontFamily = "Arial"
                });

                const int ns = OfficeXmlNamespaces.SpreadsheetML;
                var properties = sheet.TryGetExistingCell(1, 1)!.InlineString.Child(ns, "r").Child(ns, "rPr");
                properties.SetAttribute("customMetadata", "present");
            });
        }

        private static void AssertRichTextRun(
            ExcelRichTextRun run,
            string text,
            bool bold,
            bool italic,
            bool underline,
            string? fontColor,
            string? fontName,
            double? fontSize) {
            Assert.Equal(text, run.Text);
            Assert.Equal(bold, run.Bold);
            Assert.Equal(italic, run.Italic);
            Assert.Equal(underline, run.Underline);
            Assert.Equal(fontColor, run.Color?.ToArgbHex());
            Assert.Equal(fontName, run.FontFamily);
            Assert.Equal(fontSize.HasValue ? OfficeLength.Points(fontSize.Value) : (OfficeLength?)null, run.FontSize);
        }
    }
}
