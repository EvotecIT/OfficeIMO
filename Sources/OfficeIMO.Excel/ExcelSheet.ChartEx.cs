using System.Globalization;
using System.Xml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private const string ChartExGraphicDataUri = "http://schemas.microsoft.com/office/drawing/2014/chartex";

        /// <summary>The Excel 2016 (ChartEx) charts of this worksheet, wrapped as <see cref="ExcelChart"/>.</summary>
        internal IReadOnlyList<ExcelChart> ChartExCharts => Locking.ExecuteRead(_excelDocument.EnsureLock(),
            () => GetChartExPartsCore().Select(part => new ExcelChart(part)).ToArray());

        private ExcelChartExPart[] GetChartExPartsCore() {
            ExcelPartRef drawingsPart = ExcelPartRef.WorksheetForMetadata(this).Drawings;
            OfficeXmlNode worksheetDrawing = drawingsPart.IsNone ? default : drawingsPart.Root;
            if (worksheetDrawing.IsNone) return Array.Empty<ExcelChartExPart>();
            var charts = new List<ExcelChartExPart>();
            foreach (OfficeXmlNode frame in worksheetDrawing.Descendants(Xdr, "graphicFrame")) {
                if (!string.Equals(
                        frame.Child(A, "graphic").Child(A, "graphicData").Attribute("uri"),
                        ChartExGraphicDataUri,
                        StringComparison.Ordinal)) continue;
                ExcelPartRef part = TryGetModernChartPart(frame, drawingsPart);
                charts.Add(new ExcelChartExPart(
                    frame,
                    drawingsPart,
                    this,
                    part.IsNone ? null : TryExtractModernChartDataRange(part)));
            }
            return charts.ToArray();
        }

        // Writes a native Excel 2016 chart; its data goes on the workbook's hidden chart data sheet.
        private ExcelChart AddChartExChart(OfficeChartType type, OfficeChartData data, OfficeChartOptions? options) {
            ArgumentNullException.ThrowIfNull(data);
            var native = options as ExcelChartOptions;
            int row = native?.Row ?? 1;
            int column = native?.Column ?? 1;
            OfficeLength width = options?.Width ?? OfficeLength.Pixels(640);
            OfficeLength height = options?.Height ?? OfficeLength.Pixels(360);
            if (native?.ChartSheetName != null || native?.PivotTableName != null)
                throw new NotSupportedException($"{type} charts use the Excel 2016 chart format, which cannot be placed on a chart sheet or linked to a pivot table.");
            ExcelChartData excelData = ToExcelChartData(data, OfficeChartType.ColumnClustered, keepChartType: true);
            string?[] fills = data.Series.Select(series => series.Color.HasValue
                ? _excelDocument.ResolveColor(series.Color.Value)?.ToArgbHex() is { Length: 8 } argb ? argb.Substring(2) : null
                : null).ToArray();
            ExcelChartExPart part = AddChartExPart(type, excelData, row, column, width, height, options?.Title, fills);
            part.SetTotals(data);
            return ApplyChartAccessibility(new ExcelChart(part), options);
        }

        private ExcelChartExPart AddChartExPart(OfficeChartType type, ExcelChartData data, int row, int column, OfficeLength width, OfficeLength height,
            string? title, IReadOnlyList<string?> seriesFills) {
            ValidateModernChartPlacement(row, column, width, height);
            GetChartExLayout(type);
            ValidateModernChartData(data);
            ValidateModernChartText(title, nameof(title));

            using var preserveFastSaveState = _excelDocument.PreserveDirectDataSetFastSaveStateDuringDirtyMarks();
            ExcelChartDataRange? range = null;
            OfficeXmlNode frame = default;
            ExcelPartRef drawingsPart = default;
            WriteLock(() => {
                ExcelPartRef worksheetPart = ExcelPartRef.WorksheetForMetadata(this);
                OfficeXmlNode drawing = ExcelPartRef.WorksheetDrawingElement(this);
                if (drawing.Exists) {
                    string drawingRelationshipId = drawing.RelationshipAttribute("id") ?? string.Empty;
                    ExcelPartRef existingDrawingsPart = drawingRelationshipId.Length == 0 ? default : worksheetPart.GetPartById(drawingRelationshipId);
                    if (existingDrawingsPart.Kind != ExcelPartKind.Drawings) {
                        throw new InvalidOperationException("Worksheet drawing relationship is missing or invalid.");
                    }
                    drawingsPart = existingDrawingsPart;
                }

                ExcelSheet dataSheet = _excelDocument.GetOrCreateChartDataSheet();
                int startRow = _excelDocument.ReserveChartDataStartRow(
                    dataSheet,
                    GetChartDataPointCount(data) + 1);
                range = dataSheet.WriteChartData(data, startRow, 1);
                if (drawing.IsNone) {
                    drawingsPart = worksheetPart.AddNewPart(ExcelPartKind.Drawings);
                    drawingsPart.SetRootMarkup(WorksheetDrawingRootMarkup);
                    ExcelPartRef.LinkWorksheetDrawing(this, worksheetPart.GetIdOfPart(drawingsPart)!);
                } else if (drawingsPart.Root.IsNone) {
                    drawingsPart.SetRootMarkup(WorksheetDrawingRootMarkup);
                }

                ExcelPartRef chartPart = drawingsPart.AddNewPart(ExcelPartKind.ExtendedChart);
                chartPart.SetRootMarkup(System.Text.Encoding.UTF8.GetBytes(BuildChartExSpaceMarkup(data, range!, type, title, seriesFills)));
                chartPart.SaveRoot();
                // Excel refuses to open a ChartEx part that has no style and color parts.
                ApplyChartStyle(chartPart, _excelDocument.DefaultChartStylePreset ?? ExcelChartStylePreset.Default);
                string relationshipId = drawingsPart.GetIdOfPart(chartPart)!;
                long widthEmu = width.ToEmus();
                long heightEmu = height.ToEmus();
                uint id = NextDrawingId(drawingsPart);
                string name = "Chart " + id.ToString(CultureInfo.InvariantCulture);
                frame = AppendGraphicFrameAnchor(drawingsPart.Root, row, column, widthEmu, heightEmu, id, name,
                    ChartExGraphicDataUri, context => NewChartExReference(context, relationshipId));
                drawingsPart.SaveRoot();
                MarkRequiresSavePreparation();
            });
            return new ExcelChartExPart(frame, drawingsPart, this, range!);
        }

        internal static void ValidateModernChartPlacement(int row, int column, OfficeLength width, OfficeLength height) {
            if (row < 1 || row > ExcelA1.MaxRows) throw new ArgumentOutOfRangeException(nameof(row));
            if (column < 1 || column > ExcelA1.MaxColumns) throw new ArgumentOutOfRangeException(nameof(column));
            if (width <= OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(width));
            if (height <= OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(height));
        }

        internal static void ValidateModernChartData(ExcelChartData data) {
            if (data.Series.Count == 0 || data.Categories.Count == 0) {
                throw new ArgumentException("Modern charts require at least one category and one series.", nameof(data));
            }
            if (data.Series.Count >= ExcelA1.MaxColumns) {
                throw new ArgumentException(
                    "Modern chart data must fit one category column and all series within the worksheet column limit.",
                    nameof(data));
            }
            if (data.Series.Any(series => series.Values.Count != data.Categories.Count)) {
                throw new ArgumentException("Modern chart series must match the category count.", nameof(data));
            }
            if (data.Series.Any(series => series.Values.Any(value => double.IsNaN(value) || double.IsInfinity(value)))) {
                throw new ArgumentException("Modern chart series values must be finite numbers.", nameof(data));
            }
            if (data.Categories.Any(category => !IsValidModernChartText(category))
                || data.Series.Any(series => !IsValidModernChartText(series.Name))) {
                throw new ArgumentException(
                    "Modern chart categories and series names must contain valid Excel XML text.",
                    nameof(data));
            }
        }

        internal static void ValidateModernChartText(string? text, string parameterName) {
            if (!IsValidModernChartText(text)) {
                throw new ArgumentException("Modern chart text must contain valid Excel XML text.", parameterName);
            }
        }

        private static bool IsValidModernChartText(string? text) {
            string value = text ?? string.Empty;
            if (value.Length > 32_767) return false;
            try {
                XmlConvert.VerifyXmlChars(value);
                return true;
            } catch (XmlException) {
                return false;
            }
        }

        internal static string GetChartExLayout(OfficeChartType chartType) =>
            OfficeOpenXmlChartExWriter.IsChartExKind(chartType)
                ? OfficeOpenXmlChartExWriter.Layout(chartType)
                : throw new ArgumentOutOfRangeException(nameof(chartType), $"{chartType} is not an Excel 2016 chart type.");

        // The chart type of a ChartEx plot, from its series layouts; null for layouts such as region maps.
        internal static OfficeChartType? ParseChartExType(IReadOnlyList<OfficeXmlNode> series) =>
            OfficeOpenXmlChartExWriter.ParseType(series);

        internal static ExcelPartRef TryGetModernChartPart(OfficeXmlNode frame, ExcelPartRef drawingsPart) {
            OfficeXmlNode reference = frame.Child(A, "graphic").Child(A, "graphicData").Child(ChartExGraphicDataUri, "chart");
            string relationshipId = reference.RelationshipAttribute("id") ?? string.Empty;
            if (relationshipId.Length == 0) return default;
            foreach ((string Id, ExcelPartRef Part) pair in drawingsPart.Parts) {
                if (string.Equals(pair.Id, relationshipId, StringComparison.Ordinal)) {
                    return pair.Part.Kind == ExcelPartKind.ExtendedChart ? pair.Part : default;
                }
            }
            return default;
        }

        private ExcelChartDataRange? TryExtractModernChartDataRange(ExcelPartRef part) {
            OfficeXmlNode root = part.Root;
            List<OfficeXmlNode> data = ExcelDrawingXml.DescendantsNamed(root, "data");
            if (data.Count == 0) return null;

            string? categoryFormula = FirstFormulaOfDimension(data[0], "strDim", "cat");
            string sheetName;
            int firstRow, categoryColumn, lastRow;
            if (categoryFormula == null) {
                // A histogram bins its values and has no category dimension; OfficeIMO writes the categories
                // in the column before the first values.
                if (!ExcelChartUtils.TryParseSheetQualifiedRange(FirstValueFormula(data[0]), out sheetName, out string firstValues)
                    || !ExcelA1.TryParseRange(firstValues, out firstRow, out int firstValueColumn, out lastRow, out _)
                    || firstValueColumn < 2) return null;
                categoryColumn = firstValueColumn - 1;
            } else if (!ExcelChartUtils.TryParseSheetQualifiedRange(categoryFormula, out sheetName, out string categoryRange)
                || !ExcelA1.TryParseRange(categoryRange, out firstRow, out categoryColumn, out lastRow, out int lastCategoryColumn)
                || categoryColumn != lastCategoryColumn) return null;
            if (!_excelDocument.IsOwnedChartDataSheet(sheetName)) return null;

            for (int index = 0; index < data.Count; index++) {
                string? valueFormula = FirstValueFormula(data[index]);
                if (!ExcelChartUtils.TryParseSheetQualifiedRange(valueFormula, out string valueSheet, out string valueRange)
                    || !string.Equals(sheetName, valueSheet, StringComparison.OrdinalIgnoreCase)
                    || !ExcelA1.TryParseRange(valueRange, out int valueFirstRow, out int valueColumn, out int valueLastRow, out int valueLastColumn)
                    || valueFirstRow != firstRow
                    || valueLastRow != lastRow
                    || valueColumn != categoryColumn + index + 1
                    || valueLastColumn != valueColumn) return null;
            }

            bool hasHeaderRow = firstRow > 1;
            if (hasHeaderRow) {
                ExcelSheet dataSheet = _excelDocument.GetSheetForLockedOperation(sheetName);
                List<OfficeXmlNode> series = ExcelDrawingXml.Descendants(root, ChartExGraphicDataUri, "series");
                hasHeaderRow = series.Count == data.Count;
                for (int index = 0; hasHeaderRow && index < series.Count; index++) {
                    OfficeXmlNode expected = ExcelDrawingXml.FirstDescendant(series[index], ChartExGraphicDataUri, "v");
                    string expectedName = expected.IsNone ? string.Empty : expected.InnerText;
                    hasHeaderRow = dataSheet.TryGetCellText(firstRow - 1, categoryColumn + index + 1, out string actualName)
                        && string.Equals(expectedName, actualName, StringComparison.Ordinal);
                }
            }

            return new ExcelChartDataRange(
                sheetName,
                hasHeaderRow ? firstRow - 1 : firstRow,
                categoryColumn,
                lastRow - firstRow + 1,
                data.Count,
                hasHeaderRow);
        }

        private static string? FirstValueFormula(OfficeXmlNode data) =>
            FirstFormulaOfDimension(data, "numDim", "val") ?? FirstFormulaOfDimension(data, "numDim", "size");

        // The text of the first f under the first descendant dimension of this name and type, in any namespace.
        private static string? FirstFormulaOfDimension(OfficeXmlNode data, string dimensionName, string type) {
            foreach (OfficeXmlNode dimension in ExcelDrawingXml.DescendantsNamed(data, dimensionName)) {
                if (dimension.Attribute("type") != type) continue;
                OfficeXmlNode formula = ExcelDrawingXml.FirstDescendantNamed(dimension, "f");
                return formula.IsNone ? null : formula.InnerText;
            }
            return null;
        }

        internal static string BuildChartExSpaceMarkup(
            ExcelChartData data,
            ExcelChartDataRange range,
            OfficeChartType kind,
            string? title,
            IReadOnlyList<string?>? seriesFills = null) {
            var source = new OfficeOpenXmlChartExWriter.DataSource(
                ExcelChartUtils.BuildSheetQualifiedRange(range.SheetName, range.CategoriesRangeA1),
                index => ExcelChartUtils.BuildSheetQualifiedRange(range.SheetName, range.SeriesValuesRangeA1(index)));
            return OfficeOpenXmlChartExWriter.BuildChartSpace(kind, data.Categories,
                data.Series.Select(series => (series.Name, series.Values)).ToList(), title, source,
                seriesFills == null ? null : index => index < seriesFills.Count ? seriesFills[index] : null);
        }
    }
}
