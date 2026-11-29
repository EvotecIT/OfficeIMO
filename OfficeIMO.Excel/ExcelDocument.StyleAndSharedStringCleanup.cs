using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel.Utilities;
using System.Globalization;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private const int MaximumSharedStringRepairItems = 65_536;

        internal void CleanupStyleAndSharedStringArtifacts(bool save = true) {
            var workbookPart = WorkbookPartRoot;

            NormalizeStylesheet(workbookPart);
            CleanupSharedStringArtifacts(workbookPart);

            if (save) {
                WorkbookRoot.Save();
            }
        }

        private void NormalizeStylesheet(WorkbookPart workbookPart) {
            var stylesPart = workbookPart.WorkbookStylesPart ?? workbookPart.AddNewPart<WorkbookStylesPart>();
            var stylesheet = stylesPart.Stylesheet ??= CreateDefaultStylesheet();

            EnsureStylesheetPrimitives(stylesheet);

            var fonts = stylesheet.Fonts!.Elements<Font>().ToList();
            var fills = stylesheet.Fills!.Elements<Fill>().ToList();
            var borders = stylesheet.Borders!.Elements<Border>().ToList();
            var cellStyleFormats = stylesheet.CellStyleFormats!.Elements<CellFormat>().ToList();
            var cellFormats = stylesheet.CellFormats!.Elements<CellFormat>().ToList();

            uint maxFontId = (uint)Math.Max(0, fonts.Count - 1);
            uint maxFillId = (uint)Math.Max(0, fills.Count - 1);
            uint maxBorderId = (uint)Math.Max(0, borders.Count - 1);
            uint maxCellStyleFormatId = (uint)Math.Max(0, cellStyleFormats.Count - 1);

            bool stylesChanged = false;

            foreach (var cellFormat in cellFormats) {
                if (cellFormat.FontId?.Value > maxFontId) {
                    cellFormat.FontId = 0U;
                    stylesChanged = true;
                }
                if (cellFormat.FillId?.Value > maxFillId) {
                    cellFormat.FillId = 0U;
                    stylesChanged = true;
                }
                if (cellFormat.BorderId?.Value > maxBorderId) {
                    cellFormat.BorderId = 0U;
                    stylesChanged = true;
                }
                if (cellFormat.FormatId?.Value > maxCellStyleFormatId) {
                    cellFormat.FormatId = 0U;
                    stylesChanged = true;
                }
            }

            int cellFormatCount = cellFormats.Count;
            foreach (ExcelSheet sheet in GetSheetsForLockedOperation()) {
                bool worksheetChanged = false;
                foreach (ExcelGridRow row in sheet.GetOrCreateSheetData().Rows) {
                    if (row.CompactCount > 0) {
                        for (int index = 0; index < row.CompactCount; index++) {
                            ref ExcelStoredCell storedCell = ref row.CompactCellAt(index);
                            if (storedCell.HasStyle && storedCell.Style >= cellFormatCount) {
                                storedCell.Style = 0U;
                                worksheetChanged = true;
                            }
                        }
                    }
                    foreach (ExcelGridCell cell in ExcelWorksheetScan.DomCells(row)) {
                        if (cell.StyleIndex >= cellFormatCount) {
                            cell.StyleIndex = 0U;
                            worksheetChanged = true;
                        }
                    }
                }

                if (worksheetChanged) {
                    sheet.SaveWorksheetMetadata();
                }
            }

            if (stylesChanged) {
                stylesPart.Stylesheet.Save();
            }
        }

        private void CleanupSharedStringArtifacts(WorkbookPart workbookPart) {
            SharedStringTablePart? sharedStringTablePart = workbookPart.SharedStringTablePart;
            var sharedStringTable = sharedStringTablePart?.SharedStringTable;
            int itemCount = sharedStringTable?.Elements<SharedStringItem>().Count() ?? 0;
            int sharedStringCellCount = 0;
            int remainingSharedStringRepairItems = MaximumSharedStringRepairItems;
            bool sharedStringTableChanged = false;

            foreach (ExcelSheet sheet in GetSheetsForLockedOperation()) {
                bool worksheetChanged = false;
                // Returns false when the cell must become an inline string; repairs a short table otherwise.
                bool KeepSharedString(string rawValue) {
                    if (!TryParseSharedStringIndex(rawValue, out int sharedStringIndex)) {
                        return false;
                    }

                    if (sharedStringIndex >= itemCount) {
                        long repairGap = (long)sharedStringIndex - itemCount + 1L;
                        if (sharedStringTablePart == null || repairGap > remainingSharedStringRepairItems) {
                            return false;
                        }

                        sharedStringTable ??= sharedStringTablePart.SharedStringTable = new SharedStringTable();
                        remainingSharedStringRepairItems -= (int)repairGap;
                        while (itemCount <= sharedStringIndex) {
                            sharedStringTable.AppendChild(new SharedStringItem(new Text(string.Empty)));
                            itemCount++;
                        }
                        sharedStringTableChanged = true;
                    }

                    sharedStringCellCount++;
                    return true;
                }

                foreach (ExcelGridRow row in sheet.GetOrCreateSheetData().Rows) {
                    if (row.CompactCount > 0) {
                        // A stored cell is read as its DOM form would be; only a cell the cleanup rewrites joins the DOM.
                        for (int index = 0; index < row.CompactCount;) {
                            ExcelStoredCell storedCell = row.CompactCellAt(index);
                            string rawValue = storedCell.Value ?? string.Empty;
                            if (storedCell.Type != ExcelStoredCellType.SharedString || KeepSharedString(rawValue)) {
                                index++;
                                continue;
                            }
                            ConvertSharedStringCellToInlineString(row.PromoteCompactCell(index, checked((int)row.RowIndex.GetValueOrDefault())), rawValue);
                            worksheetChanged = true;
                        }
                    }

                    foreach (ExcelGridCell cell in ExcelWorksheetScan.DomCells(row)) {
                        if (!IsSharedStringCell(cell)) {
                            continue;
                        }

                        string rawValue = cell.ValueText ?? cell.Markup.InnerText;
                        if (!KeepSharedString(rawValue)) {
                            ConvertSharedStringCellToInlineString(cell, rawValue);
                            worksheetChanged = true;
                        }
                    }
                }

                if (worksheetChanged) {
                    sheet.SaveWorksheetMetadata();
                }
            }

            if (sharedStringTablePart == null) {
                return;
            }

            sharedStringTable ??= sharedStringTablePart.SharedStringTable = new SharedStringTable();

            uint expectedCount = (uint)Math.Max(sharedStringCellCount, itemCount);
            uint expectedUniqueCount = (uint)itemCount;
            if (sharedStringTable.Count?.Value != expectedCount) {
                sharedStringTable.Count = expectedCount;
                sharedStringTableChanged = true;
            }
            if (sharedStringTable.UniqueCount?.Value != expectedUniqueCount) {
                sharedStringTable.UniqueCount = expectedUniqueCount;
                sharedStringTableChanged = true;
            }

            if (sharedStringTableChanged) {
                ExcelXmlPartWriter.SavePreservingLineEndings(sharedStringTablePart.GetStream, sharedStringTable.WriteTo);
                _sharedStringCache.Clear();
                _sharedStringTableCount = itemCount;
            }
        }

        private static bool TryParseSharedStringIndex(string text, out int index) {
            index = 0;
            if (string.IsNullOrEmpty(text)) {
                return false;
            }

            int parsed = 0;
            for (int i = 0; i < text.Length; i++) {
                int digit = text[i] - '0';
                if ((uint)digit > 9U || parsed > (int.MaxValue - digit) / 10) {
                    return int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out index)
                        && index >= 0;
                }

                parsed = (parsed * 10) + digit;
            }

            index = parsed;
            return true;
        }

        private static bool IsSharedStringCell(ExcelGridCell cell) => cell.ValueType == ExcelCellValueType.SharedString;

        private static void ConvertSharedStringCellToInlineString(ExcelGridCell cell, string rawValue) {
            cell.ValueType = ExcelCellValueType.InlineString;
            cell.ValueText = null;
            cell.InlineString = default;
            var inline = cell.GetOrCreateInlineString();
            inline.Append(inline.CreateElement(inline.NamespaceId, "t")).SetInnerText(rawValue);
        }

        private static void EnsureStylesheetPrimitives(Stylesheet stylesheet) {
            if (stylesheet.Fonts == null || !stylesheet.Fonts.Elements<Font>().Any()) {
                stylesheet.Fonts = new Fonts(CreateDefaultFont());
            } else {
                var defaultFont = stylesheet.Fonts.Elements<Font>().First();
                defaultFont.FontSize ??= new FontSize { Val = OfficeTheme.Default.TypeScale.Body.ToPoints() };
                defaultFont.FontName ??= new FontName { Val = OfficeTheme.Default.Fonts.Body.Family };
            }
            stylesheet.Fonts.Count = (uint)stylesheet.Fonts.Count();

            if (stylesheet.Fills == null) {
                stylesheet.Fills = new Fills();
            }

            bool hasNoneFill = stylesheet.Fills.Elements<Fill>().Any(fill => fill.PatternFill?.PatternType?.Value == PatternValues.None);
            bool hasGray125Fill = stylesheet.Fills.Elements<Fill>().Any(fill => fill.PatternFill?.PatternType?.Value == PatternValues.Gray125);
            if (!hasNoneFill) {
                stylesheet.Fills.Append(new Fill(new PatternFill { PatternType = PatternValues.None }));
            }
            if (!hasGray125Fill) {
                stylesheet.Fills.Append(new Fill(new PatternFill { PatternType = PatternValues.Gray125 }));
            }
            stylesheet.Fills.Count = (uint)stylesheet.Fills.Count();

            if (stylesheet.Borders == null || !stylesheet.Borders.Elements<Border>().Any()) {
                stylesheet.Borders = new Borders(new Border());
            }
            stylesheet.Borders.Count = (uint)stylesheet.Borders.Count();

            if (stylesheet.CellStyleFormats == null || !stylesheet.CellStyleFormats.Elements<CellFormat>().Any()) {
                stylesheet.CellStyleFormats = new CellStyleFormats(new CellFormat {
                    NumberFormatId = 0U,
                    FontId = 0U,
                    FillId = 0U,
                    BorderId = 0U
                });
            }
            stylesheet.CellStyleFormats.Count = (uint)stylesheet.CellStyleFormats.Count();

            if (stylesheet.CellFormats == null || !stylesheet.CellFormats.Elements<CellFormat>().Any()) {
                stylesheet.CellFormats = new CellFormats(new CellFormat {
                    NumberFormatId = 0U,
                    FontId = 0U,
                    FillId = 0U,
                    BorderId = 0U,
                    FormatId = 0U
                });
            }
            stylesheet.CellFormats.Count = (uint)stylesheet.CellFormats.Count();

            if (stylesheet.CellStyles == null || !stylesheet.CellStyles.Elements<CellStyle>().Any()) {
                stylesheet.CellStyles = new CellStyles(new CellStyle {
                    Name = "Normal",
                    FormatId = 0U,
                    BuiltinId = 0U
                });
            }
            stylesheet.CellStyles.Count = (uint)stylesheet.CellStyles.Count();

            stylesheet.DifferentialFormats ??= new DifferentialFormats();
            stylesheet.DifferentialFormats.Count = (uint)stylesheet.DifferentialFormats.Count();

            stylesheet.TableStyles ??= new TableStyles {
                DefaultTableStyle = "TableStyleMedium2",
                DefaultPivotStyle = "PivotStyleLight16"
            };
            stylesheet.TableStyles.Count = (uint)stylesheet.TableStyles.Count();

            if (stylesheet.NumberingFormats != null) {
                stylesheet.NumberingFormats.Count = (uint)stylesheet.NumberingFormats.Count();
            }
        }
    }
}
