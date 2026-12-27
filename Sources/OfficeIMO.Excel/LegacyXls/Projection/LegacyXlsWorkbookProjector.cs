using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.Legacy;
using OfficeIMO.Excel.LegacyXls.Biff;
using OfficeIMO.Excel.LegacyXls.Model;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Globalization;
using System.Xml;

namespace OfficeIMO.Excel.LegacyXls.Projection {
    internal static partial class LegacyXlsWorkbookProjector {
        private const string ExternalLinkPathRelationshipType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath";

        internal static ExcelDocument ToExcelDocument(
            LegacyXlsWorkbook workbook,
            CancellationToken cancellationToken) {
            ArgumentNullException.ThrowIfNull(workbook);
            cancellationToken.ThrowIfCancellationRequested();

            ExcelDocument document = ExcelDocument.Create();
            try {
                document.DateSystem = workbook.Uses1904DateSystem
                    ? ExcelDateSystem.NineteenFour
                    : ExcelDateSystem.NineteenHundred;
                if (workbook.Worksheets.Count == 0 && workbook.ChartSheets.Count == 0) {
                    document.AddSheet("Sheet1");
                }

                // Links come first, so formulas that name a linked workbook use its link.
                ProjectExternalReferences(workbook, document, cancellationToken);
                // AddSheet can change an invalid source name, so charts find their worksheet through this map.
                var projectedSheets = new Dictionary<LegacyXlsWorksheet, ExcelSheet>();
                foreach (LegacyXlsSheetProjectionEntry sheetEntry in EnumerateSheetsInWorkbookOrder(workbook, cancellationToken)) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (sheetEntry.Worksheet != null) {
                        ExcelSheet sheet = document.AddImportedSheet(sheetEntry.Worksheet.Name, ExcelSheetNameValidationMode.Sanitize);
                        projectedSheets[sheetEntry.Worksheet] = sheet;
                        ProjectWorksheet(workbook, sheetEntry.Worksheet, sheet, cancellationToken);
                    } else if (sheetEntry.ChartSheet != null) {
                        ProjectChartSheet(sheetEntry.ChartSheet, document);
                    }
                }

                ProjectWorkbookMetadata(workbook, document, cancellationToken);
                ProjectWorksheetCharts(workbook, projectedSheets, cancellationToken);
                // A source without a window, or whose window points at a hidden sheet, must not open on a hidden tab.
                document.EnsureActiveTabVisible();

                cancellationToken.ThrowIfCancellationRequested();
                if (workbook.Protection?.IsProtected == true || workbook.WindowsLocked.HasValue) {
                    document.ProtectWorkbook(new ExcelWorkbookProtectionOptions {
                        ProtectStructure = workbook.Protection?.IsProtected == true,
                        ProtectWindows = workbook.WindowsLocked == true,
                        LegacyPasswordHash = workbook.Protection?.LegacyPasswordHash
                    });
                } else if (!string.IsNullOrWhiteSpace(workbook.Protection?.LegacyPasswordHash)) {
                    OfficeXmlNode protection = GetOrCreateWorkbookProtection(document);
                    protection.SetAttribute("workbookPassword", workbook.Protection!.LegacyPasswordHash);
                }

                ProjectWorkbookRevisionProtection(workbook, document);
                cancellationToken.ThrowIfCancellationRequested();
                // Imported formulas keep the links the source declared, used or not.
                document.KeepUnusedExternalLinks();
                return document;
            } catch {
                document.Dispose();
                throw;
            }
        }

        private static void ProjectWorkbookMetadata(
            LegacyXlsWorkbook workbook,
            ExcelDocument document,
            CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            ProjectDefinedNames(workbook, document, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            ProjectAutoFilters(workbook, document, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            ProjectExternalQueryConnections(workbook, document, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            ProjectDocumentProperties(workbook, document, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            ProjectWorkbookOptions(workbook, document);
            cancellationToken.ThrowIfCancellationRequested();
            ProjectCodeNames(workbook, document, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            ProjectSheetTabIds(workbook, document, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            ProjectCalculationSettings(workbook, document);
            cancellationToken.ThrowIfCancellationRequested();
            ProjectWorkbookWindow(workbook, document, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            ProjectWriteReservation(workbook, document);
            cancellationToken.ThrowIfCancellationRequested();
            ProjectTableStyles(workbook, document, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            ProjectCellStyles(workbook, document, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            ProjectWorkbookTheme(workbook, document, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
        }

        private static IReadOnlyList<LegacyXlsSheetProjectionEntry> EnumerateSheetsInWorkbookOrder(
            LegacyXlsWorkbook workbook,
            CancellationToken cancellationToken) {
            var sheets = new List<LegacyXlsSheetProjectionEntry>(workbook.Worksheets.Count + workbook.ChartSheets.Count);
            foreach (LegacyXlsWorksheet worksheet in workbook.Worksheets) {
                cancellationToken.ThrowIfCancellationRequested();
                sheets.Add(new LegacyXlsSheetProjectionEntry(worksheet.StreamOffset, worksheet, null));
            }

            foreach (XlsChartSheet chartSheet in workbook.ChartSheets) {
                cancellationToken.ThrowIfCancellationRequested();
                sheets.Add(new LegacyXlsSheetProjectionEntry(chartSheet.StreamOffset, null, chartSheet));
            }

            sheets.Sort((left, right) => {
                int first = workbook.NativeSheetOrder.TryGetValue(left.StreamOffset, out int leftOrder) ? leftOrder : left.StreamOffset;
                int second = workbook.NativeSheetOrder.TryGetValue(right.StreamOffset, out int rightOrder) ? rightOrder : right.StreamOffset;
                return first.CompareTo(second);
            });
            return sheets;
        }

        private readonly struct LegacyXlsSheetProjectionEntry {
            internal LegacyXlsSheetProjectionEntry(int streamOffset, LegacyXlsWorksheet? worksheet, XlsChartSheet? chartSheet) {
                StreamOffset = streamOffset;
                Worksheet = worksheet;
                ChartSheet = chartSheet;
            }

            internal int StreamOffset { get; }

            internal LegacyXlsWorksheet? Worksheet { get; }

            internal XlsChartSheet? ChartSheet { get; }
        }

        private static void ProjectWorkbookTheme(
            LegacyXlsWorkbook workbook,
            ExcelDocument document,
            CancellationToken cancellationToken) {
            foreach (LegacyXlsThemeRecord themeRecord in workbook.ThemeRecords.Reverse()) {
                cancellationToken.ThrowIfCancellationRequested();
                if (LegacyXlsThemePackageReader.TryExtractThemeXml(themeRecord, out string? themeXml)
                    && !string.IsNullOrWhiteSpace(themeXml)) {
                    document.SetWorkbookThemeXml(themeXml!);
                    return;
                }
            }

            if (workbook.ThemeRecords.Any(themeRecord => {
                cancellationToken.ThrowIfCancellationRequested();
                return themeRecord.IsDefaultThemeMarker;
            })) {
                document.ApplyOffice2007Theme();
            }
        }

        private static void ProjectTableStyles(
            LegacyXlsWorkbook workbook,
            ExcelDocument document,
            CancellationToken cancellationToken) {
            LegacyXlsTableStyleCollection? collection = workbook.TableStyleCollections.LastOrDefault();
            bool hasCustomStyles = workbook.TableStyles.Count > 0;
            bool hasDefaultStyleNames = collection != null
                && (!string.IsNullOrWhiteSpace(collection.DefaultTableStyleName)
                    || !string.IsNullOrWhiteSpace(collection.DefaultPivotStyleName));
            if (!hasCustomStyles && !hasDefaultStyleNames) {
                return;
            }

            document.EnsureWorkbookThemeAndStyles();
            document.EditWorkbookStyles(styles => styles.SetImportedTableStyles(collection, workbook.TableStyles, cancellationToken));
        }

        private static void ProjectWriteReservation(LegacyXlsWorkbook workbook, ExcelDocument document) {
            if (workbook.WriteReservation == null) {
                return;
            }

            document.SetWriteReservation(new ExcelWorkbookWriteReservationOptions {
                ReadOnlyRecommended = workbook.WriteReservation.ReadOnlyRecommended,
                UserName = workbook.WriteReservation.UserName
                    ?? (string.IsNullOrWhiteSpace(workbook.WriteReservation.LegacyPasswordHash) ? workbook.LastWriteUserName : null),
                LegacyPasswordHash = workbook.WriteReservation.LegacyPasswordHash
            });
        }

        private static void ProjectWorkbookRevisionProtection(LegacyXlsWorkbook workbook, ExcelDocument document) {
            if (!workbook.RevisionTrackingLocked.HasValue && !workbook.RevisionTrackingPasswordHash.HasValue) {
                return;
            }

            OfficeXmlNode protection = GetOrCreateWorkbookProtection(document);
            if (workbook.RevisionTrackingLocked.HasValue) {
                protection.SetBooleanAttribute("lockRevision", workbook.RevisionTrackingLocked);
            }

            if (workbook.RevisionTrackingPasswordHash.HasValue) {
                protection.SetAttribute("revisionsPassword", workbook.RevisionTrackingPasswordHash.Value.ToString("X4", CultureInfo.InvariantCulture));
            }
        }

        private static OfficeXmlNode GetOrCreateWorkbookProtection(ExcelDocument document) {
            OfficeXmlNode workbook = ExcelPartRef.Workbook(document).Root;
            OfficeXmlNode protection = workbook.Child(Main, "workbookProtection");
            if (protection.IsNone) {
                protection = workbook.CreateElement(Main, "workbookProtection");
                OpenXmlWorkbookElementOrder.InsertInOrder(workbook, protection);
            }

            return protection;
        }

        private static OfficeXmlNode GetOrCreatePrimarySheetView(ExcelSheet sheet) {
            OfficeXmlNode sheetViews = GetOrCreateSheetViews(sheet.WorksheetMetadataRoot);

            OfficeXmlNode sheetView = sheetViews.Child(Main, "sheetView");
            if (sheetView.IsNone) {
                sheetView = sheetViews.CreateElement(Main, "sheetView");
                sheetView.SetUInt32Attribute("workbookViewId", 0U);
                sheetView = sheetViews.Append(sheetView);
            } else if (sheetView.Attribute("workbookViewId") == null) {
                sheetView.SetUInt32Attribute("workbookViewId", 0U);
            }

            return sheetView;
        }

        private static OfficeXmlNode GetOrCreateSheetViews(OfficeXmlNode worksheet) {
            OfficeXmlNode sheetViews = worksheet.Child(Main, "sheetViews");
            if (sheetViews.IsNone) {
                sheetViews = worksheet.CreateElement(Main, "sheetViews");
                OfficeXmlNode sheetData = worksheet.Child(Main, "sheetData");
                sheetViews = sheetData.Exists ? worksheet.InsertBefore(sheetViews, sheetData) : worksheet.Append(sheetViews);
            }

            return sheetViews;
        }

        private static void ProjectWorksheetWindowViews(ExcelSheet sheet, LegacyXlsWorksheet legacySheet) {
            OfficeXmlNode sheetViews = GetOrCreateSheetViews(sheet.WorksheetMetadataRoot);
            OfficeXmlNode existingPane = sheetViews.Child(Main, "sheetView").Child(Main, "pane");
            OfficeXmlNode primaryPane = existingPane.Exists ? existingPane.Clone() : default;

            sheetViews.RemoveChildren(Main, "sheetView");
            for (int index = 0; index < legacySheet.WindowViews.Count; index++) {
                OfficeXmlNode sheetView = CreateSheetView(sheetViews, legacySheet.WindowViews[index], checked((uint)index));
                sheetView = sheetViews.Append(sheetView);
                if (index == 0 && primaryPane.Exists) {
                    sheetView.InsertBefore(primaryPane, sheetView.FirstChild);
                }
            }
        }

        private static OfficeXmlNode CreateSheetView(OfficeXmlNode sheetViews, LegacyXlsWorksheetWindowView view, uint workbookViewId) {
            OfficeXmlNode sheetView = sheetViews.CreateElement(Main, "sheetView");
            sheetView.SetUInt32Attribute("workbookViewId", workbookViewId);
            sheetView.SetBooleanAttribute("showFormulas", view.ShowFormulas);
            sheetView.SetBooleanAttribute("showGridLines", view.ShowGridLines);
            sheetView.SetBooleanAttribute("showRowColHeaders", view.ShowRowColumnHeadings);
            sheetView.SetBooleanAttribute("showZeros", view.ShowZeroValues);
            sheetView.SetBooleanAttribute("rightToLeft", view.RightToLeft);
            sheetView.SetBooleanAttribute("defaultGridColor", view.DefaultGridColor);
            sheetView.SetBooleanAttribute("showOutlineSymbols", view.ShowOutlineSymbols);
            sheetView.SetBooleanAttribute("tabSelected", view.TabSelected);
            sheetView.SetAttribute("view", view.PageBreakPreview ? "pageBreakPreview" : "normal");

            if (!view.DefaultGridColor && view.GridLineColorIndex.HasValue) {
                sheetView.SetUInt32Attribute("colorId", view.GridLineColorIndex.Value);
            }

            if (view.FirstVisibleRow.HasValue && view.FirstVisibleColumn.HasValue) {
                sheetView.SetAttribute("topLeftCell", ExcelA1.CellReference(view.FirstVisibleRow.Value + 1, view.FirstVisibleColumn.Value + 1));
            }

            if (view.ZoomScale.HasValue) {
                sheetView.SetUInt32Attribute("zoomScale", view.ZoomScale.Value);
            } else if (!view.PageBreakPreview && view.ZoomScaleNormal.HasValue) {
                sheetView.SetUInt32Attribute("zoomScale", view.ZoomScaleNormal.Value);
            }

            if (view.ZoomScaleNormal.HasValue) {
                sheetView.SetUInt32Attribute("zoomScaleNormal", view.ZoomScaleNormal.Value);
            }

            return sheetView;
        }

        private static void ProjectDocumentProperties(
            LegacyXlsWorkbook workbook,
            ExcelDocument document,
            CancellationToken cancellationToken) {
            LegacyXlsDocumentProperties? properties = workbook.DocumentProperties;
            if (properties == null || !properties.HasAnyProperties) {
                return;
            }

            if (properties.HasBuiltInProperties) {
                document.Properties.Title = properties.Title;
                document.Properties.Subject = properties.Subject;
                document.Properties.Author = properties.Creator;
                document.Properties.Keywords = properties.Keywords;
                document.Properties.Description = properties.Description;
                document.Properties.Category = properties.Category;
                document.Properties.LastModifiedBy = properties.LastModifiedBy;
                document.Properties.Revision = properties.Revision;
                document.Properties.Created = OfficeDocumentProperties.ToOffset(properties.Created);
                document.Properties.Modified = OfficeDocumentProperties.ToOffset(properties.Modified);
                document.Properties.LastPrinted = OfficeDocumentProperties.ToOffset(properties.LastPrinted);
            }

            if (!string.IsNullOrEmpty(properties.Company)) {
                document.ApplicationProperties.Company = properties.Company!;
            }

            if (!string.IsNullOrEmpty(properties.Manager)) {
                document.ApplicationProperties.Manager = properties.Manager!;
            }

            foreach (KeyValuePair<string, LegacyXlsDocumentPropertyValue> property in properties.CustomProperties) {
                cancellationToken.ThrowIfCancellationRequested();
                document.CustomProperties.Set(property.Key, ToExcelCustomProperty(property.Value));
            }
        }

        private static OfficeCustomProperty ToExcelCustomProperty(LegacyXlsDocumentPropertyValue property) {
            return property.Kind switch {
                LegacyXlsDocumentPropertyValueKind.Boolean => new OfficeCustomProperty(Convert.ToBoolean(property.Value, CultureInfo.InvariantCulture)),
                LegacyXlsDocumentPropertyValueKind.DateTime => new OfficeCustomProperty(Convert.ToDateTime(property.Value, CultureInfo.InvariantCulture)),
                LegacyXlsDocumentPropertyValueKind.Integer => new OfficeCustomProperty(property.Value!, OfficeCustomPropertyType.NumberInteger),
                LegacyXlsDocumentPropertyValueKind.Number => new OfficeCustomProperty(OfficeIMO.Core.Internal.OfficeRoundTripText.ToDouble(property.Value, CultureInfo.InvariantCulture)),
                LegacyXlsDocumentPropertyValueKind.Binary => new OfficeCustomProperty((byte[])property.Value!),
                _ => new OfficeCustomProperty(Convert.ToString(property.Value, CultureInfo.InvariantCulture) ?? string.Empty)
            };
        }

        private static void ProjectWorksheet(
            LegacyXlsWorkbook workbook,
            LegacyXlsWorksheet legacySheet,
            ExcelSheet sheet,
            CancellationToken cancellationToken) {
            var projectedStyles = new Dictionary<ushort, uint>();
            uint ProjectStyle(ushort sourceIndex) {
                if (projectedStyles.TryGetValue(sourceIndex, out uint index)) return index;
                LegacyXlsCellFormat? format = workbook.GetEffectiveCellFormat(sourceIndex);
                index = format == null ? 0U : sheet.GetOrCreateLegacyCellFormatStyleIndex(workbook, format);
                projectedStyles.Add(sourceIndex, index);
                return index;
            }

            // Every cell of an array formula repeats its text. Only the array itself gets the formula, with its range.
            var arrayFormulas = new List<(string Range, string Formula)>();
            var arrayCells = new HashSet<(int Row, int Column)>();
            if (legacySheet.ArrayFormulaRecords.Count != 0) {
                var formulas = new Dictionary<(int Row, int Column), string>();
                foreach (LegacyXlsCell cell in legacySheet.Cells) {
                    if (cell.IsFormula && !string.IsNullOrWhiteSpace(cell.FormulaText)) formulas[(cell.Row, cell.Column)] = cell.FormulaText!;
                }
                foreach (LegacyXlsArrayFormulaRecord array in legacySheet.ArrayFormulaRecords) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (!formulas.TryGetValue((array.FirstRow, array.FirstColumn), out string? formula) || !ShouldProjectFormula(workbook, formula)) continue;
                    // A file stores every cell of an array. A range with more cells than the worksheet has is damaged.
                    if ((array.LastRow - array.FirstRow + 1L) * (array.LastColumn - array.FirstColumn + 1L) > legacySheet.Cells.Count) {
                        arrayFormulas.Add((ExcelA1.CellReference(array.FirstRow, array.FirstColumn), formula));
                        arrayCells.Add((array.FirstRow, array.FirstColumn));
                        continue;
                    }
                    arrayFormulas.Add((array.Range, formula));
                    for (int row = array.FirstRow; row <= array.LastRow; row++) {
                        for (int column = array.FirstColumn; column <= array.LastColumn; column++) arrayCells.Add((row, column));
                    }
                }
            }

            sheet.Batch(currentSheet => {
                foreach (LegacyXlsCell cell in legacySheet.Cells) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (cell.Kind == LegacyXlsCellValueKind.Blank) {
                        ApplyCellFormat(currentSheet, cell, ProjectStyle(cell.StyleIndex));
                        continue;
                    }

                    object? value = cell.Value;
                    if (cell.Kind == LegacyXlsCellValueKind.Text
                        && value is string text
                        && TryCreateCellRichTextRuns(workbook, text, cell.TextFormattingRuns, out IReadOnlyList<ExcelRichTextRun> richTextRuns)) {
                        currentSheet.SetRichText(cell.Row, cell.Column, richTextRuns);
                    } else if (cell.Kind == LegacyXlsCellValueKind.Error && value is string errorText) {
                        currentSheet.SetLegacyErrorCellValue(cell.Row, cell.Column, errorText);
                    } else {
                        currentSheet.CellValue(cell.Row, cell.Column, value);
                    }

                    if (cell.IsFormula &&
                        !string.IsNullOrWhiteSpace(cell.FormulaText) &&
                        !arrayCells.Contains((cell.Row, cell.Column)) &&
                        ShouldProjectFormula(workbook, cell.FormulaText!)) {
                        currentSheet.CellFormula(cell.Row, cell.Column, cell.FormulaText!);
                    }

                    ApplyCellFormat(currentSheet, cell, ProjectStyle(cell.StyleIndex));
                }

                foreach ((string range, string formula) in arrayFormulas) {
                    currentSheet.SetLegacyArrayFormula(range, formula, cancellationToken);
                }

                foreach (LegacyXlsDataTable dataTable in legacySheet.DataTables) {
                    cancellationToken.ThrowIfCancellationRequested();
                    currentSheet.SetImportedDataTable(dataTable);
                }

                if (legacySheet.DefaultColumnWidth is double defaultWidth) {
                    currentSheet.SetDefaultColumnWidthExact(defaultWidth, save: false);
                }

                // COLINFO records describe column ranges. Each uncovered part of a range becomes one column
                // definition; columns past the Open XML limit cannot be represented.
                var coveredColumns = new List<(int Start, int End)>();
                foreach (LegacyXlsColumnLayout column in legacySheet.Columns) {
                    cancellationToken.ThrowIfCancellationRequested();
                    uint projectedColumnStyleIndex = column.StyleIndex is ushort style ? ProjectStyle(style) : 0U;
                    int lastColumn = Math.Min(column.EndColumn, ExcelA1.MaxColumns);
                    foreach ((int start, int end) in UncoveredColumns(column.StartColumn, lastColumn, coveredColumns)) {
                        currentSheet.SetLegacyColumnRange(start, end, column.Width, column.Hidden,
                            column.OutlineLevel, column.Collapsed, projectedColumnStyleIndex);
                    }
                }

                if (legacySheet.DefaultRowHeight.HasValue) {
                    currentSheet.SetDefaultRowHeight(OfficeLength.Points(legacySheet.DefaultRowHeight.Value), legacySheet.DefaultRowsHidden, save: false);
                }

                foreach (LegacyXlsRowLayout row in legacySheet.Rows) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (row.CustomHeight && row.Height > 0) {
                        currentSheet.SetRowHeight(row.Row, OfficeLength.Points(row.Height));
                    }

                    if (row.Hidden) {
                        currentSheet.SetRowHidden(row.Row, true);
                    }

                    if (row.OutlineLevel > 0 || row.Collapsed) {
                        currentSheet.SetRowOutline(row.Row, row.OutlineLevel, row.Collapsed, save: false);
                    }

                    uint projectedRowStyle = row.StyleIndex is ushort style ? ProjectStyle(style) : 0U;
                    if (projectedRowStyle != 0U) {
                        currentSheet.SetRowStyleIndex(row.Row, projectedRowStyle, save: false);
                    }
                }

                foreach (LegacyXlsMergedRange mergedRange in legacySheet.MergedRanges) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (mergedRange.EndColumn <= ExcelA1.MaxColumns) currentSheet.MergeRange(ToA1Range(mergedRange));
                }

                if (legacySheet.FreezePane != null) {
                    currentSheet.FreezeCore(legacySheet.FreezePane.TopRows, legacySheet.FreezePane.LeftColumns);
                    if (legacySheet.FrozenWithoutSplit == true) {
                        ApplyFrozenWithoutSplit(currentSheet);
                    }
                } else if (legacySheet.SplitPane != null) {
                    ApplySplitPane(currentSheet, legacySheet.SplitPane);
                }

                if (legacySheet.WindowViews.Count > 1) {
                    ProjectWorksheetWindowViews(currentSheet, legacySheet);
                } else {
                    OfficeXmlNode sheetView = default;

                    if (legacySheet.ZoomScale.HasValue) {
                        currentSheet.SetZoomScaleCore(legacySheet.ZoomScale.Value, save: false);
                    }

                    if (legacySheet.ZoomScaleNormal.HasValue) {
                        if (sheetView.IsNone) sheetView = GetOrCreatePrimarySheetView(currentSheet);
                        sheetView.SetUInt32Attribute("zoomScaleNormal", legacySheet.ZoomScaleNormal.Value);
                    }

                    if (legacySheet.FirstVisibleRow.HasValue && legacySheet.FirstVisibleColumn.HasValue) {
                        if (sheetView.IsNone) sheetView = GetOrCreatePrimarySheetView(currentSheet);
                        sheetView.SetAttribute("topLeftCell", ExcelA1.CellReference(legacySheet.FirstVisibleRow.Value + 1, legacySheet.FirstVisibleColumn.Value + 1));
                    }

                    if (legacySheet.ShowGridLines.HasValue) {
                        currentSheet.SetGridlinesVisibleCore(legacySheet.ShowGridLines.Value);
                    }

                    if (legacySheet.ShowFormulas.HasValue) {
                        if (sheetView.IsNone) sheetView = GetOrCreatePrimarySheetView(currentSheet);
                        sheetView.SetBooleanAttribute("showFormulas", legacySheet.ShowFormulas.Value);
                    }

                    if (legacySheet.ShowRowColumnHeadings.HasValue) {
                        currentSheet.SetRowColumnHeadingsVisibleCore(legacySheet.ShowRowColumnHeadings.Value);
                    }

                    if (legacySheet.ShowZeroValues.HasValue) {
                        currentSheet.SetZeroValuesVisibleCore(legacySheet.ShowZeroValues.Value);
                    }

                    if (legacySheet.RightToLeft.HasValue) {
                        currentSheet.SetRightToLeftCore(legacySheet.RightToLeft.Value);
                    }

                    if (legacySheet.DefaultGridColor.HasValue) {
                        if (sheetView.IsNone) sheetView = GetOrCreatePrimarySheetView(currentSheet);
                        sheetView.SetBooleanAttribute("defaultGridColor", legacySheet.DefaultGridColor.Value);
                    }

                    if (legacySheet.GridLineColorIndex.HasValue && legacySheet.DefaultGridColor == false) {
                        if (sheetView.IsNone) sheetView = GetOrCreatePrimarySheetView(currentSheet);
                        sheetView.SetUInt32Attribute("colorId", legacySheet.GridLineColorIndex.Value);
                    }

                    if (legacySheet.ShowOutlineSymbols.HasValue) {
                        if (sheetView.IsNone) sheetView = GetOrCreatePrimarySheetView(currentSheet);
                        sheetView.SetBooleanAttribute("showOutlineSymbols", legacySheet.ShowOutlineSymbols.Value);
                    }

                    if (legacySheet.TabSelected.HasValue) {
                        if (sheetView.IsNone) sheetView = GetOrCreatePrimarySheetView(currentSheet);
                        sheetView.SetBooleanAttribute("tabSelected", legacySheet.TabSelected.Value);
                    }

                    if (legacySheet.PageBreakPreview.HasValue) {
                        if (sheetView.IsNone) sheetView = GetOrCreatePrimarySheetView(currentSheet);
                        sheetView.SetAttribute("view", legacySheet.PageBreakPreview.Value ? "pageBreakPreview" : "normal");
                    }

                    if (legacySheet.PageLayoutView == true) {
                        if (sheetView.IsNone) sheetView = GetOrCreatePrimarySheetView(currentSheet);
                        sheetView.SetAttribute("view", "pageLayout");
                        if (legacySheet.PageLayoutZoomScale.HasValue) {
                            sheetView.SetUInt32Attribute("zoomScale", legacySheet.PageLayoutZoomScale.Value);
                        }
                    }
                }

                if (legacySheet.TabColorIndex.HasValue
                    && workbook.TryResolveColor(legacySheet.TabColorIndex.Value, out string? tabColorArgb)
                    && !string.IsNullOrWhiteSpace(tabColorArgb)) {
                    ApplyTabColor(currentSheet, tabColorArgb!);
                }

                foreach (LegacyXlsSelection selection in legacySheet.Selections) {
                    cancellationToken.ThrowIfCancellationRequested();
                    ProjectSelection(currentSheet, selection, legacySheet.FreezePane != null || legacySheet.SplitPane != null);
                }

                ProjectSortSettings(currentSheet, legacySheet.SortSettings);

                // The cell record holds what the cell shows; a link's own display text goes stale when the cell is edited.
                var storedCells = legacySheet.Hyperlinks.Count == 0
                    ? new HashSet<(int Row, int Column)>()
                    : new HashSet<(int Row, int Column)>(legacySheet.Cells.Select(static cell => (cell.Row, cell.Column)));
                foreach (LegacyXlsHyperlink hyperlink in legacySheet.Hyperlinks) {
                    cancellationToken.ThrowIfCancellationRequested();
                    string reference = ToA1Range(hyperlink);
                    if (!string.IsNullOrWhiteSpace(hyperlink.DisplayText) && !storedCells.Contains((hyperlink.StartRow, hyperlink.StartColumn))) {
                        currentSheet.CellValue(hyperlink.StartRow, hyperlink.StartColumn, hyperlink.DisplayText!);
                    }

                    // A link over whole rows or columns stays a link; its style is written only for a sensible number of cells.
                    bool styleCells = workbook.TryCreateCells(hyperlink.StartRow, hyperlink.StartColumn, hyperlink.EndRow, hyperlink.EndColumn);
                    if (hyperlink.IsExternal) {
                        currentSheet.AddExternalHyperlinkReference(reference, hyperlink.Target, styleCells, hyperlink.Tooltip);
                    } else {
                        currentSheet.AddInternalHyperlinkReference(reference, hyperlink.Target, styleCells, normalizeLocation: false, tooltip: hyperlink.Tooltip);
                    }
                }

                foreach (LegacyXlsDataValidation validation in legacySheet.DataValidations) {
                    cancellationToken.ThrowIfCancellationRequested();
                    LegacyXlsDataValidationProjector.Project(workbook, currentSheet, validation);
                }

                foreach (LegacyXlsConditionalFormatting conditionalFormatting in legacySheet.ConditionalFormattings) {
                    cancellationToken.ThrowIfCancellationRequested();
                    LegacyXlsConditionalFormattingProjector.Project(currentSheet, conditionalFormatting);
                }
            });

            cancellationToken.ThrowIfCancellationRequested();
            ProjectTableDefinitions(workbook, legacySheet, sheet, cancellationToken);

            foreach (LegacyXlsComment comment in legacySheet.Comments) {
                cancellationToken.ThrowIfCancellationRequested();
                ExcelCommentAnchor? anchor = ToCommentAnchor(comment.Anchor);
                if (TryCreateCommentRichTextRuns(workbook, comment, out IReadOnlyList<ExcelRichTextRun> richTextRuns)) {
                    sheet.SetLegacyCommentRichText(comment.Row, comment.Column, richTextRuns, comment.Author, comment.Visible, anchor);
                } else {
                    sheet.SetLegacyComment(comment.Row, comment.Column, comment.Text, comment.Author, comment.Visible, anchor);
                }
            }

            if (legacySheet.Protection?.IsProtected == true) {
                LegacyXlsWorksheetProtectionPermissions? permissions = legacySheet.Protection.Permissions;
                sheet.Protect(new ExcelSheetProtectionOptions {
                    LegacyPasswordHash = legacySheet.Protection.LegacyPasswordHash,
                    ProtectObjects = permissions != null ? !permissions.AllowEditObjects : legacySheet.Protection.ProtectObjects,
                    ProtectScenarios = permissions != null ? !permissions.AllowEditScenarios : legacySheet.Protection.ProtectScenarios,
                    AllowSelectLockedCells = permissions?.AllowSelectLockedCells ?? true,
                    AllowSelectUnlockedCells = permissions?.AllowSelectUnlockedCells ?? true,
                    AllowFormatCells = permissions?.AllowFormatCells ?? false,
                    AllowFormatColumns = permissions?.AllowFormatColumns ?? false,
                    AllowFormatRows = permissions?.AllowFormatRows ?? false,
                    AllowInsertColumns = permissions?.AllowInsertColumns ?? false,
                    AllowInsertRows = permissions?.AllowInsertRows ?? false,
                    AllowInsertHyperlinks = permissions?.AllowInsertHyperlinks ?? false,
                    AllowDeleteColumns = permissions?.AllowDeleteColumns ?? false,
                    AllowDeleteRows = permissions?.AllowDeleteRows ?? false,
                    AllowSort = permissions?.AllowSort ?? false,
                    AllowAutoFilter = permissions?.AllowAutoFilter ?? false,
                    AllowPivotTables = permissions?.AllowPivotTables ?? false
            });
        }

            ProjectProtectedRanges(legacySheet, sheet);
            ProjectPageSetup(legacySheet, sheet);
            ProjectWorksheetOptions(legacySheet, sheet);
            ProjectGridSet(legacySheet, sheet);
            ProjectWorksheetCalculationProperties(legacySheet, sheet);
            ProjectWorksheetPhoneticProperties(legacySheet, sheet);
            ProjectIgnoredErrors(legacySheet, sheet);
            ProjectCellWatches(legacySheet, sheet);
            ProjectDataConsolidation(workbook, legacySheet, sheet);
            ProjectScenarios(legacySheet, sheet);
            ProjectPageBreaks(legacySheet, sheet);
            cancellationToken.ThrowIfCancellationRequested();
            ProjectWorksheetImages(workbook, legacySheet, sheet, cancellationToken);
            ProjectHeaderFooterImages(workbook, legacySheet, sheet);

            if (legacySheet.Visibility != 0) {
                sheet.ApplyImportedVisibility(hidden: true, veryHidden: legacySheet.Visibility == 2);
            }
        }

        internal static bool ShouldProjectFormula(LegacyXlsWorkbook workbook, string formulaText) =>
            workbook.PreserveExternalWorkbookLinks || !ReferencesExternalWorkbook(workbook, formulaText);

        private static bool ReferencesExternalWorkbook(LegacyXlsWorkbook workbook, string formulaText) =>
            ExternalWorkbookReferenceMatchers.GetValue(
                workbook,
                static source => new ExternalWorkbookReferenceMatcher(source.ExternalReferences))
            .ReferencesExternalWorkbook(formulaText);

        private static void ProjectTableDefinitions(LegacyXlsWorkbook workbook, LegacyXlsWorksheet legacySheet, ExcelSheet sheet, CancellationToken cancellationToken) {
            if (legacySheet.TableDefinitions.Count == 0) {
                return;
            }

            OfficeIMO.Excel.ExcelTableStyle style = ResolveDefaultTableStyle(workbook);
            var tables = new List<(int FirstRow, int FirstColumn, int LastRow, int LastColumn)>();
            foreach (LegacyXlsTableDefinition tableDefinition in legacySheet.TableDefinitions) {
                cancellationToken.ThrowIfCancellationRequested();
                // Two tables cannot share cells, and a damaged one must not keep the rest of the workbook from opening.
                if (!ExcelA1.TryParseStrictRange(tableDefinition.Range, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)
                    || firstRow > lastRow || firstColumn > lastColumn
                    || tables.Any(table => firstRow <= table.LastRow && lastRow >= table.FirstRow && firstColumn <= table.LastColumn && lastColumn >= table.FirstColumn)) {
                    workbook.MutableDiagnostics.Add(new XlsImportDiagnostic(OfficeDiagnosticSeverity.Warning, "xls-biff-table-range-invalid",
                        $"The range {tableDefinition.Range} of a table is invalid or overlaps another table; its cells were kept without the table.", sheetName: legacySheet.Name));
                    continue;
                }

                tables.Add((firstRow, firstColumn, lastRow, lastColumn));
                bool createCells = workbook.TryCreateCells(firstRow, firstColumn, lastRow, lastColumn);
                sheet.AddTableAndGetName(
                    tableDefinition.Range,
                    tableDefinition.HasHeaderRow,
                    tableDefinition.Name,
                    style,
                    tableDefinition.HasAutoFilter,
                    ensureRangeCellsExist: createCells);
                ApplyTableDefinitionTotals(sheet, tableDefinition);
                ApplyTableDefinitionMetadata(sheet, tableDefinition);
                if (createCells) ApplyTableBlockLevelFormatting(workbook, sheet, tableDefinition);
            }
        }

        private static void ApplyTableDefinitionTotals(ExcelSheet sheet, LegacyXlsTableDefinition tableDefinition) {
            if (!tableDefinition.HasTotalsRow) {
                return;
            }

            ExcelPartRef tablePart = FindTableDefinitionPart(sheet, tableDefinition.Name);
            OfficeXmlNode table = tablePart.Root;
            if (table.IsNone) {
                return;
            }

            table.SetBooleanAttribute("totalsRowShown", true);
            table.SetUInt32Attribute("totalsRowCount", tableDefinition.TotalRowCount);
            tablePart.SaveRoot();
        }

        private static ExcelPartRef FindTableDefinitionPart(ExcelSheet sheet, string? name) {
            foreach (ExcelPartRef part in ExcelPartRef.Worksheet(sheet).PartsOfKind(ExcelPartKind.Table)) {
                if (string.Equals(part.Root.Attribute("name"), name, StringComparison.OrdinalIgnoreCase)) return part;
            }

            return ExcelPartRef.None;
        }

        private static void ApplyTableDefinitionMetadata(ExcelSheet sheet, LegacyXlsTableDefinition tableDefinition) {
            if (string.IsNullOrWhiteSpace(tableDefinition.StyleName)
                && string.IsNullOrWhiteSpace(tableDefinition.DisplayName)
                && string.IsNullOrWhiteSpace(tableDefinition.Comment)
                && !tableDefinition.FirstColumn.HasValue
                && !tableDefinition.LastColumn.HasValue
                && !tableDefinition.BandedRows.HasValue
                && !tableDefinition.BandedColumns.HasValue) {
                return;
            }

            ExcelPartRef tablePart = FindTableDefinitionPart(sheet, tableDefinition.Name);
            OfficeXmlNode table = tablePart.Root;
            if (table.IsNone) {
                return;
            }

            if (!string.IsNullOrWhiteSpace(tableDefinition.DisplayName)) {
                table.SetAttribute("name", tableDefinition.DisplayName);
                table.SetAttribute("displayName", tableDefinition.DisplayName);
            }

            if (!string.IsNullOrWhiteSpace(tableDefinition.Comment)) {
                table.SetAttribute("comment", tableDefinition.Comment);
            }

            if (!string.IsNullOrWhiteSpace(tableDefinition.StyleName)
                || tableDefinition.FirstColumn.HasValue
                || tableDefinition.LastColumn.HasValue
                || tableDefinition.BandedRows.HasValue
                || tableDefinition.BandedColumns.HasValue) {
                OfficeXmlNode styleInfo = table.Child(Main, "tableStyleInfo");
                if (styleInfo.IsNone) styleInfo = table.Append(table.CreateElement(Main, "tableStyleInfo"));
                if (!string.IsNullOrWhiteSpace(tableDefinition.StyleName)) {
                    styleInfo.SetAttribute("name", tableDefinition.StyleName);
                }

                if (tableDefinition.FirstColumn.HasValue) {
                    styleInfo.SetBooleanAttribute("showFirstColumn", tableDefinition.FirstColumn.Value);
                }

                if (tableDefinition.LastColumn.HasValue) {
                    styleInfo.SetBooleanAttribute("showLastColumn", tableDefinition.LastColumn.Value);
                }

                if (tableDefinition.BandedRows.HasValue) {
                    styleInfo.SetBooleanAttribute("showRowStripes", tableDefinition.BandedRows.Value);
                }

                if (tableDefinition.BandedColumns.HasValue) {
                    styleInfo.SetBooleanAttribute("showColumnStripes", tableDefinition.BandedColumns.Value);
                }
            }

            tablePart.SaveRoot();
        }

        private static OfficeIMO.Excel.ExcelTableStyle ResolveDefaultTableStyle(LegacyXlsWorkbook workbook) {
            string? defaultTableStyleName = workbook.TableStyleCollections.LastOrDefault()?.DefaultTableStyleName;
            if (!string.IsNullOrWhiteSpace(defaultTableStyleName)
                && Enum.TryParse(defaultTableStyleName, ignoreCase: true, out OfficeIMO.Excel.ExcelTableStyle tableStyle)) {
                return tableStyle;
            }

            return OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2;
        }

        private static OfficeXmlNode GetOrAppendWorksheetChild(OfficeXmlNode worksheet, string localName) {
            OfficeXmlNode child = worksheet.Child(Main, localName);
            return child.Exists ? child : worksheet.Append(worksheet.CreateElement(Main, localName));
        }

        private static void ProjectProtectedRanges(LegacyXlsWorksheet legacySheet, ExcelSheet sheet) {
            if (legacySheet.ProtectedRanges.Count == 0) {
                return;
            }

            OfficeXmlNode protectedRanges = GetOrAppendWorksheetChild(sheet.WorksheetMetadataRoot, "protectedRanges");
            foreach (LegacyXlsProtectedRange legacyRange in legacySheet.ProtectedRanges) {
                OfficeXmlNode protectedRange = protectedRanges.CreateElement(Main, "protectedRange");
                protectedRange.SetAttribute("name", legacyRange.Name);
                protectedRange.SetAttribute("sqref", string.Join(" ", legacyRange.References));
                if (!string.IsNullOrWhiteSpace(legacyRange.LegacyPasswordHash)) {
                    protectedRange.SetAttribute("password", legacyRange.LegacyPasswordHash);
                }

                protectedRanges.Append(protectedRange);
            }

            sheet.EnsureWorksheetElementOrder();
        }

        private static void ProjectIgnoredErrors(LegacyXlsWorksheet legacySheet, ExcelSheet sheet) {
            if (legacySheet.IgnoredErrors.Count == 0) {
                return;
            }

            OfficeXmlNode ignoredErrors = GetOrAppendWorksheetChild(sheet.WorksheetMetadataRoot, "ignoredErrors");
            foreach (LegacyXlsIgnoredError legacyError in legacySheet.IgnoredErrors) {
                OfficeXmlNode ignoredError = ignoredErrors.CreateElement(Main, "ignoredError");
                ignoredError.SetAttribute("sqref", string.Join(" ", legacyError.References));
                if (legacyError.EvaluationError) ignoredError.SetBooleanAttribute("evalError", true);
                if (legacyError.EmptyCellReference) ignoredError.SetBooleanAttribute("emptyCellReference", true);
                if (legacyError.NumberStoredAsText) ignoredError.SetBooleanAttribute("numberStoredAsText", true);
                if (legacyError.FormulaRange) ignoredError.SetBooleanAttribute("formulaRange", true);
                if (legacyError.Formula) ignoredError.SetBooleanAttribute("formula", true);
                if (legacyError.TwoDigitTextYear) ignoredError.SetBooleanAttribute("twoDigitTextYear", true);
                if (legacyError.UnlockedFormula) ignoredError.SetBooleanAttribute("unlockedFormula", true);
                if (legacyError.ListDataValidation) ignoredError.SetBooleanAttribute("listDataValidation", true);
                ignoredErrors.Append(ignoredError);
            }

            sheet.EnsureWorksheetElementOrder();
        }

        private static void ProjectCellWatches(LegacyXlsWorksheet legacySheet, ExcelSheet sheet) {
            if (legacySheet.CellWatches.Count == 0) {
                return;
            }

            OfficeXmlNode worksheet = ExcelPartRef.Worksheet(sheet).Root;
            OfficeXmlNode cellWatches = worksheet.Child(Main, "cellWatches");
            if (cellWatches.IsNone) {
                cellWatches = worksheet.Append(worksheet.CreateElement(Main, "cellWatches"));
            }
            foreach (LegacyXlsCellWatch legacyCellWatch in legacySheet.CellWatches) {
                OfficeXmlNode cellWatch = cellWatches.Append(cellWatches.CreateElement(Main, "cellWatch"));
                cellWatch.SetAttribute("r", legacyCellWatch.CellReference);
            }

            sheet.EnsureWorksheetElementOrder();
        }

        private static void ProjectScenarios(LegacyXlsWorksheet legacySheet, ExcelSheet sheet) {
            if (legacySheet.Scenarios.Count == 0) {
                return;
            }

            OfficeXmlNode scenarios = GetOrAppendWorksheetChild(sheet.WorksheetMetadataRoot, "scenarios");
            LegacyXlsScenarioManager? manager = legacySheet.ScenarioManager;
            if (manager != null) {
                if (manager.CurrentScenarioIndex >= 0) scenarios.SetUInt32Attribute("current", (uint)manager.CurrentScenarioIndex);
                if (manager.ShownScenarioIndex >= 0) scenarios.SetUInt32Attribute("show", (uint)manager.ShownScenarioIndex);
                if (manager.ResultRanges.Count > 0) {
                    scenarios.SetAttribute("sqref", string.Join(" ", manager.ResultRanges));
                }
            }

            foreach (LegacyXlsScenario legacyScenario in legacySheet.Scenarios) {
                OfficeXmlNode scenario = scenarios.CreateElement(Main, "scenario");
                scenario.SetAttribute("name", legacyScenario.Name);
                scenario.SetUInt32Attribute("count", (uint)legacyScenario.InputCells.Count);
                if (legacyScenario.Locked) scenario.SetBooleanAttribute("locked", true);
                if (legacyScenario.Hidden) scenario.SetBooleanAttribute("hidden", true);
                if (!string.IsNullOrEmpty(legacyScenario.User)) scenario.SetAttribute("user", legacyScenario.User);
                if (!string.IsNullOrEmpty(legacyScenario.Comment)) scenario.SetAttribute("comment", legacyScenario.Comment);

                foreach (LegacyXlsScenarioInputCell inputCell in legacyScenario.InputCells) {
                    OfficeXmlNode openXmlInputCell = scenario.CreateElement(Main, "inputCells");
                    openXmlInputCell.SetAttribute("r", inputCell.CellReference);
                    openXmlInputCell.SetAttribute("val", inputCell.Value);
                    if (inputCell.Deleted) openXmlInputCell.SetBooleanAttribute("deleted", true);
                    scenario.Append(openXmlInputCell);
                }

                scenarios.Append(scenario);
            }

            sheet.EnsureWorksheetElementOrder();
        }

        private static void ProjectDataConsolidation(LegacyXlsWorkbook workbook, LegacyXlsWorksheet legacySheet, ExcelSheet sheet) {
            LegacyXlsDataConsolidationSettings? legacySettings = legacySheet.DataConsolidationSettings;
            if (legacySettings == null) {
                return;
            }

            OfficeXmlNode dataConsolidate = GetOrAppendWorksheetChild(sheet.WorksheetMetadataRoot, "dataConsolidate");
            dataConsolidate.SetAttribute("function", ToDataConsolidateFunction(legacySettings.Function));
            if (legacySettings.UsesLeftLabels) dataConsolidate.SetBooleanAttribute("leftLabels", true);
            if (legacySettings.UsesTopLabels) dataConsolidate.SetBooleanAttribute("topLabels", true);
            if (legacySettings.LinksToSourceData) dataConsolidate.SetBooleanAttribute("link", true);
            IReadOnlyList<LegacyXlsDataConsolidationReference> references = GetProjectedDataConsolidationReferences(workbook, legacySheet);
            if (references.Count > 0) {
                OfficeXmlNode dataReferences = GetOrAppendChild(dataConsolidate, "dataRefs");
                foreach (LegacyXlsDataConsolidationReference reference in references) {
                    OfficeXmlNode dataReference = dataReferences.CreateElement(Main, "dataRef");
                    dataReference.SetAttribute("ref", reference.CellRange);
                    if (reference.SourceKind == LegacyXlsDataConsolidationSourceKind.ExternalVirtualPath) {
                        if (!workbook.PreserveExternalWorkbookLinks) {
                            continue;
                        }

                        string? relationshipId = AddExternalDataConsolidationRelationship(sheet, reference.Source);
                        if (relationshipId == null) {
                            continue;
                        }

                        dataReference.SetAttribute(OfficeXmlNamespaces.Relationships, "id", relationshipId);
                    } else {
                        dataReference.SetAttribute("sheet", reference.Source);
                    }

                    dataReferences.Append(dataReference);
                }

                dataReferences.SetUInt32Attribute("count", (uint)dataReferences.Children(Main, "dataRef").Count);
            }

            IReadOnlyList<LegacyXlsDataConsolidationName> names = GetProjectedDataConsolidationNames(workbook, legacySheet);
            if (names.Count > 0) {
                OfficeXmlNode dataReferences = GetOrAppendChild(dataConsolidate, "dataRefs");
                foreach (LegacyXlsDataConsolidationName name in names) {
                    OfficeXmlNode reference = dataReferences.CreateElement(Main, "dataRef");
                    reference.SetAttribute("name", name.Name);
                    if (name.SourceKind == LegacyXlsDataConsolidationSourceKind.ExternalVirtualPath) {
                        if (!workbook.PreserveExternalWorkbookLinks) {
                            continue;
                        }

                        string? relationshipId = AddExternalDataConsolidationRelationship(sheet, name.Source);
                        if (relationshipId == null) {
                            continue;
                        }

                        reference.SetAttribute(OfficeXmlNamespaces.Relationships, "id", relationshipId);
                    } else if (!string.IsNullOrWhiteSpace(name.Source)) {
                        reference.SetAttribute("sheet", name.Source);
                    }

                    dataReferences.Append(reference);
                }

                dataReferences.SetUInt32Attribute("count", (uint)dataReferences.Children(Main, "dataRef").Count);
            }

            sheet.EnsureWorksheetElementOrder();
        }

        private static OfficeXmlNode GetOrAppendChild(OfficeXmlNode parent, string localName) {
            OfficeXmlNode child = parent.Child(Main, localName);
            return child.Exists ? child : parent.Append(parent.CreateElement(Main, localName));
        }

        private static IReadOnlyList<LegacyXlsDataConsolidationReference> GetProjectedDataConsolidationReferences(LegacyXlsWorkbook workbook, LegacyXlsWorksheet legacySheet) {
            if (legacySheet.DataConsolidationSettings == null) {
                return Array.Empty<LegacyXlsDataConsolidationReference>();
            }

            int ownerCount = workbook.Worksheets.Count(item => item.DataConsolidationSettings != null);
            if (ownerCount != 1) {
                return Array.Empty<LegacyXlsDataConsolidationReference>();
            }

            return workbook.DataConsolidationReferences
                .Where(reference => reference.SourceKind == LegacyXlsDataConsolidationSourceKind.SelfReference
                    || reference.SourceKind == LegacyXlsDataConsolidationSourceKind.ExternalVirtualPath)
                .ToArray();
        }

        private static IReadOnlyList<LegacyXlsDataConsolidationName> GetProjectedDataConsolidationNames(LegacyXlsWorkbook workbook, LegacyXlsWorksheet legacySheet) {
            if (legacySheet.DataConsolidationSettings == null) {
                return Array.Empty<LegacyXlsDataConsolidationName>();
            }

            int ownerCount = workbook.Worksheets.Count(item => item.DataConsolidationSettings != null);
            if (ownerCount != 1) {
                return Array.Empty<LegacyXlsDataConsolidationName>();
            }

            return workbook.DataConsolidationNames
                .Where(name => name.SourceKind == LegacyXlsDataConsolidationSourceKind.SelfReference
                    || name.SourceKind == LegacyXlsDataConsolidationSourceKind.ExternalVirtualPath)
                .ToArray();
        }

        private static string? AddExternalDataConsolidationRelationship(ExcelSheet sheet, string source) {
            if (!TryCreateExternalTargetUri(source, out Uri? targetUri) || targetUri == null) {
                return null;
            }

            return ExcelPartRef.Worksheet(sheet).AddExternalReference(ExternalLinkPathRelationshipType, targetUri);
        }

        private static string ToDataConsolidateFunction(LegacyXlsDataConsolidationFunction function) {
            switch (function) {
                case LegacyXlsDataConsolidationFunction.Average:
                    return "average";
                case LegacyXlsDataConsolidationFunction.CountNumbers:
                    return "countNums";
                case LegacyXlsDataConsolidationFunction.Count:
                    return "count";
                case LegacyXlsDataConsolidationFunction.Maximum:
                    return "max";
                case LegacyXlsDataConsolidationFunction.Minimum:
                    return "min";
                case LegacyXlsDataConsolidationFunction.Product:
                    return "product";
                case LegacyXlsDataConsolidationFunction.StandardDeviation:
                    return "stdDev";
                case LegacyXlsDataConsolidationFunction.StandardDeviationP:
                    return "stdDevp";
                case LegacyXlsDataConsolidationFunction.Variance:
                    return "var";
                case LegacyXlsDataConsolidationFunction.VarianceP:
                    return "varp";
                default:
                    return "sum";
            }
        }

        private static void ProjectSelection(ExcelSheet sheet, LegacyXlsSelection selection, bool hasFrozenPane) {
            string activeCell = ExcelA1.CellReference(selection.ActiveRow, selection.ActiveColumn);
            IReadOnlyList<string> selectedRanges = selection.SelectedRanges
                .Select(range => range.Reference)
                .ToArray();
            sheet.SetWorksheetSelection(activeCell, selectedRanges, hasFrozenPane ? ToPaneToken(selection.Pane) : null, save: false);
        }

        private static void ProjectSortSettings(ExcelSheet sheet, LegacyXlsSortSettings? sortSettings) {
            if (sortSettings == null) {
                return;
            }

            var conditions = new List<(string Reference, bool Descending)>(3);
            int firstRow = int.MaxValue;
            int firstColumn = int.MaxValue;
            int lastRow = 0;
            int lastColumn = 0;

            if (!TryAppendSortCondition(conditions, sortSettings.Key1, sortSettings.Key1Descending, ref firstRow, ref firstColumn, ref lastRow, ref lastColumn)
                || !TryAppendSortCondition(conditions, sortSettings.Key2, sortSettings.Key2Descending, ref firstRow, ref firstColumn, ref lastRow, ref lastColumn)
                || !TryAppendSortCondition(conditions, sortSettings.Key3, sortSettings.Key3Descending, ref firstRow, ref firstColumn, ref lastRow, ref lastColumn)
                || conditions.Count == 0) {
                return;
            }

            OfficeXmlNode worksheet = sheet.WorksheetMetadataRoot;
            worksheet.RemoveChildren(Main, "sortState");
            OfficeXmlNode sortState = worksheet.Append(worksheet.CreateElement(Main, "sortState"));
            sortState.SetAttribute("ref", BuildA1Range(firstRow, firstColumn, lastRow, lastColumn));
            if (sortSettings.SortLeftToRight) {
                sortState.SetBooleanAttribute("columnSort", true);
            }

            if (sortSettings.CaseSensitive) {
                sortState.SetBooleanAttribute("caseSensitive", true);
            }

            if (sortSettings.UsePhoneticInformation) {
                sortState.SetAttribute("sortMethod", "pinYin");
            }

            foreach ((string reference, bool descending) in conditions) {
                OfficeXmlNode condition = sortState.Append(sortState.CreateElement(Main, "sortCondition"));
                condition.SetAttribute("ref", reference);
                condition.SetAttribute("sortBy", "value");
                if (descending) {
                    condition.SetBooleanAttribute("descending", true);
                }
            }

            sheet.EnsureWorksheetElementOrder();
        }

        private static bool TryAppendSortCondition(
            ICollection<(string Reference, bool Descending)> conditions,
            string? reference,
            bool descending,
            ref int firstRow,
            ref int firstColumn,
            ref int lastRow,
            ref int lastColumn) {
            if (string.IsNullOrWhiteSpace(reference)) {
                return true;
            }

            if (!TryNormalizeSortReference(reference!, out string normalizedReference, out int r1, out int c1, out int r2, out int c2)) {
                return false;
            }

            firstRow = Math.Min(firstRow, r1);
            firstColumn = Math.Min(firstColumn, c1);
            lastRow = Math.Max(lastRow, r2);
            lastColumn = Math.Max(lastColumn, c2);

            conditions.Add((normalizedReference, descending));
            return true;
        }

        private static bool TryNormalizeSortReference(string reference, out string normalizedReference, out int r1, out int c1, out int r2, out int c2) {
            normalizedReference = string.Empty;
            r1 = c1 = r2 = c2 = 0;

            string normalized = reference.Trim().Replace("$", string.Empty);
            if (normalized.IndexOfAny(new[] { '!', ',' }) >= 0 || normalized.Any(char.IsWhiteSpace)) {
                return false;
            }

            if (ExcelA1.TryParseRange(normalized, out r1, out c1, out r2, out c2)) {
                normalizedReference = BuildA1Range(r1, c1, r2, c2);
                return true;
            }

            if (ExcelA1.TryParseCellReferenceFast(normalized, out r1, out c1)) {
                r2 = r1;
                c2 = c1;
                normalizedReference = ExcelA1.CellReference(r1, c1);
                return true;
            }

            return false;
        }

        private static string BuildA1Range(int firstRow, int firstColumn, int lastRow, int lastColumn) {
            return ExcelA1.CellReference(firstRow, firstColumn) + ":" + ExcelA1.CellReference(lastRow, lastColumn);
        }

        private static string? ToPaneToken(byte pane) => pane switch {
            0x00 => "bottomRight",
            0x01 => "topRight",
            0x02 => "bottomLeft",
            0x03 => "topLeft",
            _ => null
        };

        private static void ApplySplitPane(ExcelSheet sheet, LegacyXlsSplitPane splitPane) {
            OfficeXmlNode sheetView = GetOrCreatePrimarySheetView(sheet);
            sheetView.RemoveChildren(Main, "pane");
            OfficeXmlNode pane = sheetView.CreateElement(Main, "pane");
            pane.SetDoubleAttribute("xSplit", splitPane.HorizontalSplit);
            pane.SetDoubleAttribute("ySplit", splitPane.VerticalSplit);
            pane.SetAttribute("topLeftCell", ExcelA1.CellReference(splitPane.TopRow + 1, splitPane.LeftColumn + 1));
            string? activePane = ToPaneToken(splitPane.ActivePane);
            if (activePane != null) {
                pane.SetAttribute("activePane", activePane);
            }

            pane.SetAttribute("state", "split");
            sheetView.InsertBefore(pane, sheetView.FirstChild);
        }

        private static void ApplyFrozenWithoutSplit(ExcelSheet sheet) {
            OfficeXmlNode pane = GetOrCreatePrimarySheetView(sheet).Child(Main, "pane");
            if (pane.Exists) {
                pane.SetAttribute("state", "frozenSplit");
            }
        }

        private static void ApplyTabColor(ExcelSheet sheet, string argb) {
            OfficeXmlNode properties = GetOrCreateSheetProperties(sheet.WorksheetMetadataRoot);
            properties.RemoveChildren(Main, "tabColor");
            OfficeXmlNode tabColor = properties.CreateElement(Main, "tabColor");
            tabColor.SetAttribute("rgb", argb);
            properties.InsertBefore(tabColor, properties.FirstChild);
        }

        private static void ProjectWorksheetOptions(LegacyXlsWorksheet legacySheet, ExcelSheet sheet) {
            if (!legacySheet.ApplyOutlineStyles.HasValue
                && !legacySheet.SummaryRowsBelow.HasValue
                && !legacySheet.SummaryColumnsRightWhenLeftToRight.HasValue) {
                return;
            }

            OfficeXmlNode properties = GetOrCreateSheetProperties(sheet.WorksheetMetadataRoot);
            OfficeXmlNode outlineProperties = GetOrCreateOutlineProperties(properties);
            if (legacySheet.ApplyOutlineStyles.HasValue) {
                outlineProperties.SetBooleanAttribute("applyStyles", legacySheet.ApplyOutlineStyles.Value);
            }

            if (legacySheet.SummaryRowsBelow.HasValue) {
                outlineProperties.SetBooleanAttribute("summaryBelow", legacySheet.SummaryRowsBelow.Value);
            }

            if (legacySheet.SummaryColumnsRightWhenLeftToRight.HasValue) {
                outlineProperties.SetBooleanAttribute("summaryRight", legacySheet.SummaryColumnsRightWhenLeftToRight.Value);
            }
        }

        private static void ProjectGridSet(LegacyXlsWorksheet legacySheet, ExcelSheet sheet) {
            if (!legacySheet.GridSet.HasValue) {
                return;
            }

            GetOrAppendWorksheetChild(sheet.WorksheetMetadataRoot, "printOptions").SetBooleanAttribute("gridLinesSet", legacySheet.GridSet.Value);
            sheet.EnsureWorksheetElementOrder();
        }

        private static void ProjectWorksheetCalculationProperties(LegacyXlsWorksheet legacySheet, ExcelSheet sheet) {
            if (legacySheet.FullCalculationOnLoad != true) {
                return;
            }

            GetOrAppendWorksheetChild(sheet.WorksheetMetadataRoot, "sheetCalcPr").SetBooleanAttribute("fullCalcOnLoad", true);
            sheet.EnsureWorksheetElementOrder();
        }

        private static void ProjectWorksheetPhoneticProperties(LegacyXlsWorksheet legacySheet, ExcelSheet sheet) {
            LegacyXlsPhoneticSettings? settings = legacySheet.PhoneticSettings;
            if (settings == null) {
                return;
            }

            OfficeXmlNode worksheet = sheet.WorksheetMetadataRoot;
            worksheet.RemoveChildren(Main, "phoneticPr");
            OfficeXmlNode phonetic = worksheet.Append(worksheet.CreateElement(Main, "phoneticPr"));
            phonetic.SetUInt32Attribute("fontId", settings.FontId);
            phonetic.SetAttribute("type", ToPhoneticValues(settings.Type));
            phonetic.SetAttribute("alignment", ToPhoneticAlignmentValues(settings.Alignment));
            sheet.EnsureWorksheetElementOrder();
        }

        private static string ToPhoneticValues(LegacyXlsPhoneticType value) {
            return value switch {
                LegacyXlsPhoneticType.HalfWidthKatakana => "halfwidthKatakana",
                LegacyXlsPhoneticType.FullWidthKatakana => "fullwidthKatakana",
                LegacyXlsPhoneticType.Hiragana => "Hiragana",
                LegacyXlsPhoneticType.NoConversion => "noConversion",
                _ => "fullwidthKatakana"
            };
        }

        private static string ToPhoneticAlignmentValues(LegacyXlsPhoneticAlignment value) {
            return value switch {
                LegacyXlsPhoneticAlignment.NoControl => "noControl",
                LegacyXlsPhoneticAlignment.Left => "left",
                LegacyXlsPhoneticAlignment.Center => "center",
                LegacyXlsPhoneticAlignment.Distributed => "distributed",
                _ => "left"
            };
        }

        private static OfficeXmlNode GetOrCreateSheetProperties(OfficeXmlNode worksheet) {
            OfficeXmlNode properties = worksheet.Child(Main, "sheetPr");
            if (properties.Exists) {
                return properties;
            }

            properties = worksheet.CreateElement(Main, "sheetPr");
            OfficeXmlNode dimension = worksheet.Child(Main, "dimension");
            return worksheet.InsertBefore(properties, dimension.Exists ? dimension : worksheet.FirstChild);
        }

        private static OfficeXmlNode GetOrCreateOutlineProperties(OfficeXmlNode properties) {
            OfficeXmlNode outlineProperties = properties.Child(Main, "outlinePr");
            if (outlineProperties.Exists) {
                return outlineProperties;
            }

            outlineProperties = properties.CreateElement(Main, "outlinePr");
            return properties.InsertBefore(outlineProperties, properties.Child(Main, "pageSetUpPr"));
        }

        private static ExcelCommentAnchor? ToCommentAnchor(LegacyXlsDrawingAnchor? anchor) {
            return anchor == null
                ? null
                : new ExcelCommentAnchor(
                    anchor.StartColumn,
                    anchor.StartDx,
                    anchor.StartRow,
                    anchor.StartDy,
                    anchor.EndColumn,
                    anchor.EndDx,
                    anchor.EndRow,
                    anchor.EndDy);
        }

        internal static void ProjectDefinedNames(
            LegacyXlsWorkbook workbook,
            ExcelDocument document,
            CancellationToken cancellationToken) {
            IReadOnlyDictionary<int, int> worksheetIndexByProjectedSheetIndex =
                CreateWorksheetIndexByProjectedSheetIndex(workbook, cancellationToken);
            foreach (LegacyXlsDefinedName definedName in workbook.DefinedNames) {
                cancellationToken.ThrowIfCancellationRequested();
                if (!workbook.PreserveExternalWorkbookLinks && ReferencesExternalWorkbook(workbook, definedName.Reference)) {
                    continue;
                }
                // BIFF8 calls a newer function through a hidden name; SpreadsheetML has the function name in the formula.
                if (BiffNamedFunctions.IsFutureFunctionName(definedName)) continue;

                ExcelSheet? scope = definedName.LocalSheetIndex.HasValue
                    && worksheetIndexByProjectedSheetIndex.TryGetValue(definedName.LocalSheetIndex.Value, out int worksheetIndex)
                    && worksheetIndex < document.Sheets.Count
                    ? document.Sheets[worksheetIndex]
                    : null;
                if (definedName.LocalSheetIndex.HasValue && scope == null) {
                    AppendRawDefinedName(document, definedName);
                    continue;
                }

                if (scope != null
                    && string.Equals(definedName.Name, "_xlnm.Print_Titles", StringComparison.OrdinalIgnoreCase)
                    && TryParsePrintTitles(definedName.Reference, scope, out int? firstRow, out int? lastRow, out int? firstColumn, out int? lastColumn)) {
                    document.SetPrintTitlesCore(scope, firstRow, lastRow, firstColumn, lastColumn, save: false);
                    continue;
                }

                if (scope != null
                    && string.Equals(definedName.Name, "_FilterDatabase", StringComparison.OrdinalIgnoreCase)
                    && TryParseScopedRange(definedName.Reference, scope, out string autoFilterRange)) {
                    scope.AddAutoFilterCore(autoFilterRange);
                }

                // SetNamedRange would read the error in #REF!$A$1 as the name of a sheet.
                bool refersToDeletedSheet = definedName.Reference.StartsWith("#REF!", StringComparison.Ordinal);
                // It would also make a reference that depends on the cell using the name absolute.
                if (refersToDeletedSheet || ExcelFormulaDefinedName.ContainsRelativeReferences(definedName.Reference)
                    || !TrySetNamedRange(document, definedName, scope)) {
                    AppendRawDefinedName(document, definedName);
                }
            }
        }

        private static bool TrySetNamedRange(ExcelDocument document, LegacyXlsDefinedName definedName, ExcelSheet? scope) {
            try {
                document.SetNamedRange(
                    definedName.Name,
                    definedName.Reference,
                    scope,
                    save: false,
                    hidden: definedName.Hidden,
                    validationMode: ExcelDefinedNameValidationMode.Strict);
                return true;
            } catch (ArgumentException) {
                return false;
            }
        }

        private static void AppendRawDefinedName(ExcelDocument document, LegacyXlsDefinedName definedName) {
            OfficeXmlNode workbook = ExcelPartRef.Workbook(document).Root;
            OfficeXmlNode definedNames = workbook.Child(Main, "definedNames");
            if (definedNames.IsNone) {
                definedNames = workbook.CreateElement(Main, "definedNames");
                OpenXmlWorkbookElementOrder.InsertInOrder(workbook, definedNames);
            }

            OfficeXmlNode openXmlName = definedNames.CreateElement(Main, "definedName");
            openXmlName.SetAttribute("name", definedName.Name);
            if (definedName.LocalSheetIndex.HasValue) {
                openXmlName.SetUInt32Attribute("localSheetId", checked((uint)definedName.LocalSheetIndex.Value));
            }

            if (definedName.Hidden) {
                openXmlName.SetBooleanAttribute("hidden", true);
            }

            openXmlName.SetInnerText(ExcelFormulaReferenceRewriter.ResizeRelativeWrap(
                definedName.Reference, 65536, 256, ExcelA1.MaxRows, ExcelA1.MaxColumns));
            definedNames.Append(openXmlName);
        }

        private static bool TryGetAutoFilterRange(
            LegacyXlsWorkbook workbook,
            ExcelSheet sheet,
            int worksheetIndex,
            IReadOnlyDictionary<int, int> worksheetIndexByProjectedSheetIndex,
            CancellationToken cancellationToken,
            out string autoFilterRange) {
            autoFilterRange = string.Empty;
            foreach (LegacyXlsDefinedName definedName in workbook.DefinedNames) {
                cancellationToken.ThrowIfCancellationRequested();
                if (definedName.LocalSheetIndex.HasValue
                    && worksheetIndexByProjectedSheetIndex.TryGetValue(definedName.LocalSheetIndex.Value, out int scopedWorksheetIndex)
                    && scopedWorksheetIndex == worksheetIndex
                    && string.Equals(definedName.Name, "_FilterDatabase", StringComparison.OrdinalIgnoreCase)
                    && TryParseScopedRange(definedName.Reference, sheet, out autoFilterRange)) {
                    return true;
                }
            }

            return false;
        }

        private static IReadOnlyDictionary<int, int> CreateWorksheetIndexByProjectedSheetIndex(
            LegacyXlsWorkbook workbook,
            CancellationToken cancellationToken) {
            var result = new Dictionary<int, int>();
            int projectedSheetIndex = 0;
            int worksheetIndex = 0;
            foreach (LegacyXlsSheetProjectionEntry sheetEntry in EnumerateSheetsInWorkbookOrder(workbook, cancellationToken)) {
                cancellationToken.ThrowIfCancellationRequested();
                if (sheetEntry.Worksheet != null) {
                    result[projectedSheetIndex] = worksheetIndex++;
                }

                projectedSheetIndex++;
            }

            return result;
        }

        private static void ProjectExternalReferences(
            LegacyXlsWorkbook workbook,
            ExcelDocument document,
            CancellationToken cancellationToken) {
            if (!workbook.PreserveExternalWorkbookLinks) {
                return;
            }

            ExcelPartRef workbookPart = ExcelPartRef.Workbook(document);
            OfficeXmlNode workbookRoot = workbookPart.Root;
            if (workbookRoot.IsNone) {
                throw new InvalidOperationException("Workbook is null.");
            }

            foreach (LegacyXlsExternalReference reference in workbook.ExternalReferences) {
                cancellationToken.ThrowIfCancellationRequested();
                if (reference.Kind != LegacyXlsExternalReferenceKind.ExternalWorkbook
                    || string.IsNullOrWhiteSpace(reference.Target)) {
                    continue;
                }

                if (!TryCreateExternalTargetUri(reference.Target!, out Uri? targetUri) || targetUri == null) {
                    continue;
                }

                ExcelPartRef externalWorkbookPart = workbookPart.AddExternalWorkbookPart();
                string relationshipId = externalWorkbookPart.AddExternalReference(ExternalLinkPathRelationshipType, targetUri);
                externalWorkbookPart.Feed(CreateExternalLinkMarkup(relationshipId, reference, cancellationToken));

                OfficeXmlNode externalReferences = GetOrCreateExternalReferences(workbookRoot);
                OfficeXmlNode externalReference = externalReferences.Append(externalReferences.CreateElement(Main, "externalReference"));
                externalReference.SetAttribute(OfficeXmlNamespaces.Relationships, "id", workbookPart.GetIdOfPart(externalWorkbookPart));
            }
        }

        private static OfficeXmlNode GetOrCreateExternalReferences(OfficeXmlNode workbook) {
            OfficeXmlNode externalReferences = workbook.Child(Main, "externalReferences");
            if (externalReferences.Exists) {
                return externalReferences;
            }

            externalReferences = workbook.CreateElement(Main, "externalReferences");
            OfficeXmlNode before = default;
            foreach (string name in ExternalReferencesFollowers) {
                before = workbook.Child(Main, name);
                if (before.Exists) {
                    break;
                }
            }

            return workbook.InsertBefore(externalReferences, before);
        }

        private static readonly string[] ExternalReferencesFollowers = {
            "definedNames", "calcPr", "oleSize", "customWorkbookViews", "pivotCaches",
            "webPublishing", "fileRecoveryPr", "webPublishObjects", "extLst"
        };

        // Writes the external link part the way the package writer serializes a new link: x-prefixed main namespace, no BOM.
        private static byte[] CreateExternalLinkMarkup(
            string relationshipId,
            LegacyXlsExternalReference reference,
            CancellationToken cancellationToken) {
            const string MainNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            const string RelationshipsNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
            using var output = new MemoryStream();
            using (XmlWriter writer = XmlWriter.Create(output, new XmlWriterSettings { Encoding = new UTF8Encoding(false) })) {
                writer.WriteStartDocument();
                writer.WriteStartElement("x", "externalLink", MainNamespace);
                writer.WriteStartElement("x", "externalBook", MainNamespace);
                writer.WriteAttributeString("r", "id", RelationshipsNamespace, relationshipId);
                if (reference.SheetNames.Count > 0) {
                    writer.WriteStartElement("x", "sheetNames", MainNamespace);
                    foreach (string sheetName in reference.SheetNames) {
                        if (string.IsNullOrWhiteSpace(sheetName)) {
                            continue;
                        }

                        cancellationToken.ThrowIfCancellationRequested();
                        writer.WriteStartElement("x", "sheetName", MainNamespace);
                        writer.WriteAttributeString("val", sheetName);
                        writer.WriteEndElement();
                    }

                    writer.WriteEndElement();
                }

                bool namesStarted = false;
                foreach (LegacyXlsExternalName name in reference.ExternalNames) {
                    if (string.IsNullOrWhiteSpace(name.Name)) {
                        continue;
                    }

                    cancellationToken.ThrowIfCancellationRequested();
                    if (!namesStarted) {
                        writer.WriteStartElement("x", "definedNames", MainNamespace);
                        namesStarted = true;
                    }

                    writer.WriteStartElement("x", "definedName", MainNamespace);
                    writer.WriteAttributeString("name", name.Name);
                    if (name.LocalSheetIndex.HasValue && name.LocalSheetIndex.Value >= 0) {
                        writer.WriteAttributeString("sheetId", ((uint)name.LocalSheetIndex.Value).ToString(CultureInfo.InvariantCulture));
                    }

                    writer.WriteEndElement();
                }

                if (namesStarted) {
                    writer.WriteEndElement();
                }

                writer.WriteEndElement();
                writer.WriteEndElement();
                writer.WriteEndDocument();
            }

            return output.ToArray();
        }

        private static bool TryCreateExternalTargetUri(string target, out Uri? uri) {
            string normalized = RemoveControlCharacters(target);
            uri = null;
            if (string.IsNullOrWhiteSpace(normalized)) {
                return false;
            }

            return Uri.TryCreate(normalized, UriKind.RelativeOrAbsolute, out uri);
        }

        private static string RemoveControlCharacters(string value) {
            StringBuilder? sanitized = null;
            for (int i = 0; i < value.Length; i++) {
                if (!char.IsControl(value[i])) {
                    sanitized?.Append(value[i]);
                    continue;
                }

                sanitized ??= new StringBuilder(value.Length).Append(value, 0, i);
            }

            return sanitized == null ? value : sanitized.ToString();
        }

        private static bool TryCreateCommentRichTextRuns(
            LegacyXlsWorkbook workbook,
            LegacyXlsComment comment,
            out IReadOnlyList<ExcelRichTextRun> richTextRuns) {
            List<LegacyXlsTextFormattingRun> runs = comment.FormattingRuns
                .Select(run => new LegacyXlsTextFormattingRun(run.StartCharacter, run.FontIndex)).ToList();
            // A comment has no cell font: text before its first run is in the default font.
            if (runs.Count > 0 && runs.All(run => run.StartCharacter != 0)) runs.Insert(0, new LegacyXlsTextFormattingRun(0, 0));
            return TryCreateRichTextRuns(workbook, comment.Text, runs, out richTextRuns);
        }

        private static bool TryCreateCellRichTextRuns(
            LegacyXlsWorkbook workbook,
            string text,
            IReadOnlyList<LegacyXlsTextFormattingRun> formattingRuns,
            out IReadOnlyList<ExcelRichTextRun> richTextRuns) {
            richTextRuns = Array.Empty<ExcelRichTextRun>();
            // Every cell of a shared string gets its own copy of the text and runs.
            return formattingRuns.Count != 0
                && workbook.TryExpandText(text.Length + 64L * formattingRuns.Count)
                && TryCreateRichTextRuns(workbook, text, formattingRuns, out richTextRuns);
        }

        private static bool TryCreateRichTextRuns(
            LegacyXlsWorkbook workbook,
            string text,
            IEnumerable<LegacyXlsTextFormattingRun> formattingRuns,
            out IReadOnlyList<ExcelRichTextRun> richTextRuns) {
            richTextRuns = Array.Empty<ExcelRichTextRun>();
            if (string.IsNullOrEmpty(text)) {
                return false;
            }

            List<LegacyXlsTextFormattingRun> runs = formattingRuns
                .Where(run => run.StartCharacter < text.Length)
                .OrderBy(run => run.StartCharacter)
                .ToList();
            if (runs.Count == 0) {
                return false;
            }

            // Text before the first formatting run is in the font of the cell.
            var projectedRuns = new List<ExcelRichTextRun>(runs.Count + 1);
            if (runs[0].StartCharacter != 0) projectedRuns.Add(new ExcelRichTextRun(text.Substring(0, runs[0].StartCharacter)));
            for (int i = 0; i < runs.Count; i++) {
                int start = runs[i].StartCharacter;
                int end = i + 1 < runs.Count ? runs[i + 1].StartCharacter : text.Length;
                if (end <= start) {
                    continue;
                }

                var projectedRun = new ExcelRichTextRun(text.Substring(start, end - start));
                LegacyXlsFont? font = workbook.GetFont(runs[i].FontIndex);
                if (font != null) {
                    projectedRun.Bold = font.Bold;
                    projectedRun.Italic = font.Italic;
                    projectedRun.Strikethrough = font.Strikeout;
                    projectedRun.UnderlineStyle = ExcelStylesheet.GetLegacyUnderlineStyle(font.UnderlineStyle)
                        ?? (font.Underline ? OfficeTextDecorationStyle.Single : OfficeTextDecorationStyle.None);
                    projectedRun.FontFamily = font.Name;
                    projectedRun.FontSize = font.Size.HasValue ? OfficeLength.Points(font.Size.Value) : (OfficeLength?)null;
                    projectedRun.Baseline = ExcelStylesheet.GetLegacyVerticalTextAlignment(font.Escapement);
                    projectedRun.Outline = font.Outline;
                    projectedRun.Shadow = font.Shadow;
                    projectedRun.Condense = font.Condense;
                    projectedRun.Extend = font.Extend;
                    projectedRun.FontFamilyClassification = font.Family;
                    projectedRun.FontCharacterSet = font.CharacterSet;
                    if (workbook.TryResolveColor(font.ColorIndex, out string? fontColor)) {
                        projectedRun.Color = ExcelColor.FromSpreadsheetColor(null, null, null, fontColor);
                    }
                }

                projectedRuns.Add(projectedRun);
            }

            richTextRuns = projectedRuns;
            return projectedRuns.Count > 0;
        }

        private static bool TryParsePrintTitles(
            string reference,
            ExcelSheet scope,
            out int? firstRow,
            out int? lastRow,
            out int? firstColumn,
            out int? lastColumn) {
            firstRow = null;
            lastRow = null;
            firstColumn = null;
            lastColumn = null;

            bool parsedAny = false;
            foreach (string part in SplitDefinedNameReferenceList(reference)) {
                if (!SheetNameLookup.TryParseSheetQualifiedReference(part, out string sheetName, out string localReference, allowExternalWorkbookReferences: false)
                    || !SheetNameLookup.Matches(scope.Name, sheetName)) {
                    return false;
                }

                string normalized = localReference.Replace("$", string.Empty);
                int separator = normalized.IndexOf(':');
                if (separator <= 0 || separator >= normalized.Length - 1) {
                    return false;
                }

                string start = normalized.Substring(0, separator);
                string end = normalized.Substring(separator + 1);
                if (int.TryParse(start, NumberStyles.None, CultureInfo.InvariantCulture, out int parsedFirstRow)
                    && int.TryParse(end, NumberStyles.None, CultureInfo.InvariantCulture, out int parsedLastRow)
                    && parsedFirstRow > 0
                    && parsedLastRow >= parsedFirstRow) {
                    firstRow = parsedFirstRow;
                    lastRow = parsedLastRow;
                    parsedAny = true;
                    continue;
                }

                int parsedFirstColumn = ExcelA1.ColumnLettersToIndex(start);
                int parsedLastColumn = ExcelA1.ColumnLettersToIndex(end);
                if (parsedFirstColumn <= 0 || parsedLastColumn < parsedFirstColumn) {
                    return false;
                }

                firstColumn = parsedFirstColumn;
                lastColumn = parsedLastColumn;
                parsedAny = true;
            }

            return parsedAny;
        }

        private static bool TryParseScopedRange(string reference, ExcelSheet scope, out string localRange) {
            localRange = string.Empty;
            if (!SheetNameLookup.TryParseSheetQualifiedReference(reference, out string sheetName, out string parsedReference, allowExternalWorkbookReferences: false)
                || !SheetNameLookup.Matches(scope.Name, sheetName)) {
                return false;
            }

            localRange = parsedReference.Replace("$", string.Empty);
            return localRange.Length > 0;
        }

        private static IReadOnlyList<string> SplitDefinedNameReferenceList(string text) {
            var parts = new List<string>();
            var current = new System.Text.StringBuilder(text.Length);
            bool inQuote = false;

            for (int i = 0; i < text.Length; i++) {
                char ch = text[i];
                if (ch == '\'') {
                    current.Append(ch);
                    if (inQuote && i + 1 < text.Length && text[i + 1] == '\'') {
                        current.Append(text[++i]);
                    } else {
                        inQuote = !inQuote;
                    }
                    continue;
                }

                if (ch == ',' && !inQuote) {
                    string part = current.ToString().Trim();
                    if (part.Length > 0) {
                        parts.Add(part);
                    }

                    current.Clear();
                    continue;
                }

                current.Append(ch);
            }

            string finalPart = current.ToString().Trim();
            if (finalPart.Length > 0) {
                parts.Add(finalPart);
            }

            return parts;
        }

        private static void ProjectPageBreaks(LegacyXlsWorksheet legacySheet, ExcelSheet sheet) {
            foreach (LegacyXlsPageBreak pageBreak in legacySheet.RowPageBreaks) {
                sheet.AddManualRowPageBreak(pageBreak.Position, save: false);
            }

            foreach (LegacyXlsPageBreak pageBreak in legacySheet.ColumnPageBreaks) {
                sheet.AddManualColumnPageBreak(pageBreak.Position, save: false);
            }
        }

        private static void ProjectPageSetup(LegacyXlsWorksheet legacySheet, ExcelSheet sheet) {
            LegacyXlsPageSetup? pageSetup = legacySheet.PageSetup;
            if (pageSetup == null) {
                return;
            }

            if (pageSetup.LeftMargin.HasValue
                || pageSetup.RightMargin.HasValue
                || pageSetup.TopMargin.HasValue
                || pageSetup.BottomMargin.HasValue
                || pageSetup.HeaderMargin.HasValue
                || pageSetup.FooterMargin.HasValue) {
                sheet.SetMarginsCore(
                    OfficeLength.Inches(pageSetup.LeftMargin ?? 0.7d),
                    OfficeLength.Inches(pageSetup.RightMargin ?? 0.7d),
                    OfficeLength.Inches(pageSetup.TopMargin ?? 0.75d),
                    OfficeLength.Inches(pageSetup.BottomMargin ?? 0.75d),
                    OfficeLength.Inches(pageSetup.HeaderMargin ?? 0.3d),
                    OfficeLength.Inches(pageSetup.FooterMargin ?? 0.3d));
            }

            if (pageSetup.Landscape.HasValue) {
                sheet.SetOrientationCore(pageSetup.Landscape.Value ? OfficePageOrientation.Landscape : OfficePageOrientation.Portrait);
            }

            if (pageSetup.PrintGridLines.HasValue
                || pageSetup.PrintHeadings.HasValue
                || pageSetup.HorizontalCentered.HasValue
                || pageSetup.VerticalCentered.HasValue) {
                sheet.SetPrintOptionsCore(
                    pageSetup.PrintGridLines,
                    pageSetup.PrintHeadings,
                    pageSetup.HorizontalCentered,
                    pageSetup.VerticalCentered,
                    save: false);
            }

            uint? fitToWidth = pageSetup.FitToWidth.HasValue ? pageSetup.FitToWidth.Value : null;
            uint? fitToHeight = pageSetup.FitToHeight.HasValue ? pageSetup.FitToHeight.Value : null;
            uint? scale = pageSetup.Scale.HasValue ? pageSetup.Scale.Value : null;
            if (fitToWidth.HasValue || fitToHeight.HasValue || scale.HasValue || pageSetup.PageOrder.HasValue) {
                sheet.SetPageSetupCore(fitToWidth, fitToHeight, scale, pageSetup.PageOrder);
            }

            if (pageSetup.FitToPage.HasValue) {
                sheet.SetFitToPage(pageSetup.FitToPage.Value);
            }

            if (!string.IsNullOrEmpty(pageSetup.HeaderText)
                || !string.IsNullOrEmpty(pageSetup.FooterText)
                || pageSetup.DifferentFirstHeaderFooter.HasValue
                || pageSetup.DifferentOddEvenHeaderFooter.HasValue
                || pageSetup.ScaleHeaderFooterWithDocument.HasValue
                || pageSetup.AlignHeaderFooterWithMargins.HasValue) {
                var header = SplitHeaderFooterText(pageSetup.HeaderText);
                var footer = SplitHeaderFooterText(pageSetup.FooterText);
                sheet.SetHeaderFooterCore(
                    header.Left,
                    header.Center,
                    header.Right,
                    footer.Left,
                    footer.Center,
                    footer.Right,
                    pageSetup.DifferentFirstHeaderFooter == true,
                    pageSetup.DifferentOddEvenHeaderFooter == true,
                    pageSetup.AlignHeaderFooterWithMargins ?? true,
                    pageSetup.ScaleHeaderFooterWithDocument ?? true);
            }

            if (pageSetup.DifferentFirstHeaderFooter == true
                || !string.IsNullOrEmpty(pageSetup.FirstHeaderText)
                || !string.IsNullOrEmpty(pageSetup.FirstFooterText)) {
                var firstHeader = SplitHeaderFooterText(pageSetup.FirstHeaderText);
                var firstFooter = SplitHeaderFooterText(pageSetup.FirstFooterText);
                sheet.SetFirstPageHeaderFooterCore(
                    firstHeader.Left,
                    firstHeader.Center,
                    firstHeader.Right,
                    firstFooter.Left,
                    firstFooter.Center,
                    firstFooter.Right,
                    enabled: true);
            }

            if (pageSetup.DifferentOddEvenHeaderFooter == true
                || !string.IsNullOrEmpty(pageSetup.EvenHeaderText)
                || !string.IsNullOrEmpty(pageSetup.EvenFooterText)) {
                var evenHeader = SplitHeaderFooterText(pageSetup.EvenHeaderText);
                var evenFooter = SplitHeaderFooterText(pageSetup.EvenFooterText);
                sheet.SetEvenPageHeaderFooterCore(
                    evenHeader.Left,
                    evenHeader.Center,
                    evenHeader.Right,
                    evenFooter.Left,
                    evenFooter.Center,
                    evenFooter.Right,
                    enabled: true);
            }
        }

        private static (string? Left, string? Center, string? Right) SplitHeaderFooterText(string? text) {
            if (string.IsNullOrEmpty(text)) {
                return (null, null, null);
            }

            if (!ContainsHeaderFooterSectionMarker(text!)) {
                return (null, text, null);
            }

            string? left = null;
            string? center = null;
            string? right = null;
            int i = 0;
            while (i < text!.Length) {
                if (text[i] != '&' || i + 1 >= text.Length) {
                    i++;
                    continue;
                }

                char section = text[i + 1];
                if (section != 'L' && section != 'C' && section != 'R') {
                    i += 2;
                    continue;
                }

                i += 2;
                int start = i;
                while (i < text.Length) {
                    if (text[i] == '&' && i + 1 < text.Length) {
                        char next = text[i + 1];
                        if (next == 'L' || next == 'C' || next == 'R') {
                            break;
                        }
                    }

                    i++;
                }

                string value = text.Substring(start, i - start);
                if (section == 'L') {
                    left = AppendHeaderFooterSection(left, value);
                } else if (section == 'C') {
                    center = AppendHeaderFooterSection(center, value);
                } else {
                    right = AppendHeaderFooterSection(right, value);
                }
            }

            return (left, center, right);
        }

        private static bool ContainsHeaderFooterSectionMarker(string text) {
            return text.IndexOf("&L", StringComparison.Ordinal) >= 0
                || text.IndexOf("&C", StringComparison.Ordinal) >= 0
                || text.IndexOf("&R", StringComparison.Ordinal) >= 0;
        }

        private static string? AppendHeaderFooterSection(string? current, string value) {
            if (value.Length == 0) {
                return current;
            }

            return current == null ? value : current + value;
        }

        private static void ApplyCellFormat(ExcelSheet sheet, LegacyXlsCell cell, uint styleIndex) {
            if (styleIndex != 0U) {
                sheet.SetCellStyleIndex(cell.Row, cell.Column, styleIndex, save: false);
            }
        }

        private static string ToA1Range(LegacyXlsMergedRange mergedRange) {
            string start = ExcelA1.CellReference(mergedRange.StartRow, mergedRange.StartColumn);
            string end = ExcelA1.CellReference(mergedRange.EndRow, mergedRange.EndColumn);
            return start == end ? start : start + ":" + end;
        }

        private static string ToA1Range(LegacyXlsHyperlink hyperlink) {
            string start = ExcelA1.CellReference(hyperlink.StartRow, hyperlink.StartColumn);
            string end = ExcelA1.CellReference(hyperlink.EndRow, hyperlink.EndColumn);
            return start == end ? start : start + ":" + end;
        }

        /// <summary>Returns the parts of [start, end] not yet covered and records the whole range as covered.</summary>
        private static List<(int Start, int End)> UncoveredColumns(int start, int end, List<(int Start, int End)> covered) {
            var result = new List<(int Start, int End)>();
            if (start < 1 || end < start) return result;
            int next = start;
            foreach ((int coveredStart, int coveredEnd) in covered) {
                if (coveredEnd < next) continue;
                if (coveredStart > end) break;
                if (coveredStart > next) result.Add((next, coveredStart - 1));
                next = Math.Max(next, coveredEnd + 1);
                if (next > end) break;
            }
            if (next <= end) result.Add((next, end));

            covered.Add((start, end));
            covered.Sort((left, right) => left.Start.CompareTo(right.Start));
            for (int index = covered.Count - 1; index > 0; index--) {
                if (covered[index].Start <= covered[index - 1].End + 1) {
                    covered[index - 1] = (covered[index - 1].Start, Math.Max(covered[index - 1].End, covered[index].End));
                    covered.RemoveAt(index);
                }
            }
            return result;
        }
    }
}
