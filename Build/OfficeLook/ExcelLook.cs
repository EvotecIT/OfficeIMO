using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using static OfficeIMO.OfficeLook.Samples;

namespace OfficeIMO.OfficeLook;

/// <summary>Writes the Excel files. Row 1 of every sheet has its code and name, row 2 the expected look, and the feature starts at row 4.</summary>
internal static class ExcelLook {
    internal static void Write(LookBook book) {
        Charts(book);
        ChartOptions(book);
        Cells(book);
        Conditional(book);
        Tables(book);
        Pivots(book);
        Drawings(book);
        Printing(book);
    }

    private sealed class Sheets(LookBook book, ExcelDocument document, string file) {
        internal void Sheet(string code, string title, string expected, Action<ExcelSheet> body, bool fitsPage = false) {
            LookPage page = book.Add(file, code, title, expected);
            book.Try(page, () => {
                string name = $"{code} {title}".Replace(":", "").Replace("/", "-");
                ExcelSheet sheet = document.AddSheet(name.Length > 31 ? name[..31].TrimEnd() : name);
                sheet.Cell("A1").Value($"{code}  {title}").Bold().FontSize(Pt(16)).Color(Navy);
                // A caption over nine columns stays within the width of a printed page.
                sheet.Range(fitsPage ? "A2:I2" : "A2:N2").Merge();
                sheet.Cell("A2").Value("Should show: " + expected).Italic().Color(Gray).WrapText().VerticalAlignment(ExcelVerticalAlignment.Top);
                sheet.RowHeight(2, Pt(fitsPage ? 64 : 48));
                if (!fitsPage) {
                    sheet.PageSetup.FitToWidth = 1;
                    sheet.PageSetup.FitToHeight = 0;
                }
                body(sheet);
            });
        }
    }

    private static void Workbook(LookBook book, string file, Action<ExcelDocument, Sheets> body) {
        using ExcelDocument document = ExcelDocument.Create(book.PathFor(file));
        body(document, new Sheets(book, document, file));
        document.Save();
        foreach (var error in document.ValidateDocument())
            if (!error.Description.Contains("incomplete for the extended chart", StringComparison.Ordinal)) book.Problem($"{file}: {error.Description}");
    }

    private static ExcelChartOptions At(string title, int row = 4, int column = 1) =>
        new() { Row = row, Column = column, Width = Cm(17), Height = Cm(10), Title = title };

    private static void Charts(LookBook book) => Workbook(book, "excel-charts.xlsx", (document, sheets) => {
        int number = 0;
        foreach (ChartSample sample in Samples.Charts()) {
            sheets.Sheet($"XC{++number:00}", $"Chart: {sample.Name}", sample.Expected, sheet => {
                ExcelChart chart = sample.Type == OfficeChartType.Bubble ? Bubbles(sheet, sample) : sheet.AddChart(sample.Type, sample.Data, At(sample.Name));
                if (!sample.IsOffice2016) chart.Legend(OfficeChartLegendPosition.Right);
            });
        }
    });

    private static ExcelChart Bubbles(ExcelSheet sheet, ChartSample sample) {
        OfficeSeries series = sample.Data.Series[0];
        for (int index = 0; index < series.Values.Count; index++) {
            sheet.Cell(30 + index, 1).Value(series.XValues![index]);
            sheet.Cell(30 + index, 2).Value(series.Values[index]);
            sheet.Cell(30 + index, 3).Value(series.BubbleSizes![index]);
        }
        return sheet.AddChart(sample.Type, ExcelChartDataRange.From(new[] { new ExcelChartSeriesRange(series.Name, "A30:A33", "B30:B33", "C30:C33") }), At(sample.Name));
    }

    private static void ChartOptions(LookBook book) => Workbook(book, "excel-chart-options.xlsx", (document, sheets) => {
        int number = 0;
        void Page(string title, string expected, Action<ExcelSheet> body) => sheets.Sheet($"XO{++number:00}", title, expected, body);
        Page("Axis titles and scale", "A column chart with the axis titles Quarter and Tons. The value axis goes from 0 to 100 in steps of 25 with dashed or solid light gray lines. The legend is at the bottom.", sheet =>
            sheet.AddChart(OfficeChartType.ColumnClustered, Quarters(), At("Axis titles")).CategoryAxisTitle("Quarter").ValueAxisTitle("Tons")
                .ValueAxisScale(minimum: 0, maximum: 100, majorUnit: 25).ValueAxisGridlines(showMajor: true, lineColor: OfficeColor.Parse("BFBFBF")).Legend(OfficeChartLegendPosition.Bottom));
        Page("Text and area colors", "Chart title in red 20 pt, category names in blue bold, light blue chart background, white plot background with an orange frame.", sheet =>
            sheet.AddChart(OfficeChartType.ColumnClustered, Quarters(), At("Colors")).TitleTextStyle(fontSize: Pt(20), bold: true, color: Red)
                .CategoryAxisLabelTextStyle(bold: true, color: Blue).ChartAreaStyle(fillColor: Pale, lineColor: Navy, lineWidth: Pt(2)).PlotAreaStyle(fillColor: White, lineColor: Orange, lineWidth: Pt(1.5)));
        Page("Data labels", "A number above every North column on a yellow label with a border. The Q4 label of North is larger, bold and red. South and West have no labels.", sheet =>
            sheet.AddChart(OfficeChartType.ColumnClustered, Quarters(), At("Data labels"))
                .SetSeriesDataLabels(0, new OfficeChartDataLabelTemplate { ShowValue = true, Position = OfficeChartDataLabelPosition.OutsideEnd, FillColor = OfficeColor.Parse("FFF2CC"), LineColor = Gold, LineWidth = Pt(0.75) })
                .SetSeriesDataLabels(0, 3, new OfficeChartDataLabelTemplate { ShowValue = true, Position = OfficeChartDataLabelPosition.OutsideEnd, FontSize = Pt(16), Bold = true, TextColor = Red }));
        Page("Pie labels, angle and pulled slice", "The slices carry name and percentage outside the pie. The Rent slice is pulled out. The first slice starts at three o'clock. No label lies on the legend at the right.", sheet =>
            sheet.AddChart(OfficeChartType.Pie, OneSeries(), At("Pie labels")).RadialLayout(new OfficeChartRadialLayout(90)).SetDataPointExplosion(0, 0, 25)
                .DataLabels(new OfficeChartDataLabelTemplate { ShowPercent = true, ShowCategoryName = true, ShowValue = false, Position = OfficeChartDataLabelPosition.OutsideEnd })
                // Below the pie, Excel puts the label of the pulled slice on the legend.
                .Legend(OfficeChartLegendPosition.Right));
        Page("Doughnut hole", "A thin ring: the hole takes about 80% of its width.", sheet =>
            sheet.AddChart(OfficeChartType.Doughnut, OneSeries(), At("Thin ring")).RadialLayout(new OfficeChartRadialLayout(0, 80)));
        Page("Column and line, second axis", "Blue columns for Tons on the left axis, and an orange line for Price on its own axis at the right (0 to about 6).", sheet =>
            sheet.AddChart(OfficeChartType.ColumnClustered, WordLook.Combined(), At("Tons and price")));
        Page("Trend lines", "Five dots per series. The first series has a straight red line with its equation and R squared, the second a curved green line.", sheet => {
            var data = new OfficeChartData(new[] { "1", "2", "3", "4", "5" }, new[] {
                new OfficeSeries("Rope", new[] { 2d, 4.5, 5.5, 8.5, 10 }) { XValues = new[] { 1d, 2, 3, 4, 5 }, ShowMarkers = true, ConnectLine = false },
                new OfficeSeries("Paint", new[] { 1d, 2, 5, 10, 17 }) { XValues = new[] { 1d, 2, 3, 4, 5 }, ShowMarkers = true, ConnectLine = false } });
            sheet.AddChart(OfficeChartType.Scatter, data, At("Trend lines"))
                .SetSeriesTrendline(0, new OfficeChartTrendline(OfficeChartTrendlineType.Linear, displayEquation: true, displayRSquared: true, color: Red))
                .SetSeriesTrendline(1, new OfficeChartTrendline(OfficeChartTrendlineType.Polynomial, order: 2, color: Green));
        });
        Page("Error bars", "Every North point has a vertical bar of the same size (5 up and 5 down) with short ends.", sheet =>
            sheet.AddChart(OfficeChartType.Line, Quarters(), At("Error bars")).SetSeriesErrorBars(0, new OfficeChartErrorBars(OfficeChartErrorBarValueType.Fixed, 5)));
        Page("Markers", "Three lines with different markers: large red circles, blue squares and green triangles.", sheet =>
            sheet.AddChart(OfficeChartType.Line, Quarters(), At("Markers"))
                .SetSeriesMarker(0, OfficeChartMarkerShape.Circle, Pt(12), Red, Red).SetSeriesMarker(1, OfficeChartMarkerShape.Square, Pt(9), Blue, Blue).SetSeriesMarker(2, OfficeChartMarkerShape.Triangle, Pt(9), Green, Green));
        Page("Series and point fills", "North is orange, South is green, West is invisible and leaves a gap. The Q2 column of North is filled with diagonal stripes.", sheet =>
            sheet.AddChart(OfficeChartType.ColumnClustered, Quarters(), At("Fills")).SetSeriesFillColor(0, Orange).SetSeriesFillColor(1, Green).SetSeriesNoFill(2, noLine: false)
                .SetDataPointStyle(0, 1, new OfficeChartPointStyle(fillColor: White, hatch: OfficeChartHatchPattern.ForwardDiagonal, hatchColor: Navy, outlineColor: Navy)));
        Page("Logarithmic axis", "Columns for 10, 100, 1,000 and 10,000 that grow in equal steps. The axis reads 1, 10, 100, 1000, 10000.", sheet =>
            sheet.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "A", "B", "C", "D" }, new[] { new OfficeSeries("Count", new[] { 10d, 100, 1000, 10000 }) }), At("Logarithmic"))
                .ValueAxisScale(logScale: true, logBase: 10));
        Page("Thousands on the axis", "The value axis reads 0, 5, 10 and so on up to 45 with the text Thousands beside it, not 10000 and 20000.", sheet =>
            sheet.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "Q1", "Q2" }, new[] { new OfficeSeries("Sales", new[] { 24000d, 41000 }) }), At("Thousands"))
                .ValueAxisDisplayUnits(OfficeChartDisplayUnit.Thousands));
        Page("Reversed and turned labels", "The quarters run from Q4 at the left to Q1 at the right, their names are turned by 45 degrees, and the value axis is at the right.", sheet =>
            sheet.AddChart(OfficeChartType.ColumnClustered, Quarters(), At("Reversed")).CategoryAxisReverseOrder().CategoryAxisLabelRotation(45));
        Page("Chart with no title or legend", "Only the columns and the axes. No title, not even \"Chart Title\", and no legend.", sheet =>
            sheet.AddChart(OfficeChartType.ColumnClustered, Quarters(), new ExcelChartOptions { Row = 4, Column = 1, Width = Cm(17), Height = Cm(10) }).ClearTitle().HideLegend());
        Page("Style preset", "The chart looks like a new Excel chart: thin gray lines, gray text, no frame around the plot.", sheet =>
            sheet.AddChart(OfficeChartType.ColumnClustered, Quarters(), At("Style preset")).ApplyStylePreset());
        Page("Chart from cells", "A small table in A4:C8 and beside it a column chart with the same numbers. When a number changes, the chart follows.", sheet => {
            object?[,] rows = { { "Quarter", "Actual", "Target" }, { "Q1", 42, 45 }, { "Q2", 58, 55 }, { "Q3", 67, 65 }, { "Q4", 81, 75 } };
            sheet.Range("A4:C8").Values(rows);
            sheet.AddChart(OfficeChartType.ColumnClustered, "A4:C8", At("Actual and target", 4, 5));
        });
        Page("Chart sheet", "Next to this sheet is a tab \"Chart only\" that has no cells, just one large pie chart.", sheet =>
            sheet.AddChart(OfficeChartType.Pie, OneSeries(), new ExcelChartOptions { Title = "Chart sheet", ChartSheetName = "Chart only" }));
        Page("One labelled point", "Only the Q3 column of North has a label, and it is just its number. The other columns have none.", sheet =>
            sheet.AddChart(OfficeChartType.ColumnClustered, Quarters(), At("One label")).SetSeriesDataLabels(0, 2, new OfficeChartDataLabelTemplate { ShowValue = true }));
    });

    private static void Cells(LookBook book) => Workbook(book, "excel-cells.xlsx", (document, sheets) => {
        sheets.Sheet("XF01", "Fonts", "Each cell in column A looks the way it reads. The last cell mixes red, bold blue, and a raised 2.", sheet => {
            sheet.ColumnWidth(1, ExcelColumnWidth.Characters(40));
            int row = 4;
            sheet.Cell(row++, 1).Value("Bold").Bold();
            sheet.Cell(row++, 1).Value("Italic").Italic();
            sheet.Cell(row++, 1).Value("Underlined").Underline();
            sheet.Cell(row++, 1).Value("Double accounting underline").UnderlineStyle(OfficeTextDecorationStyle.DoubleAccounting);
            sheet.Cell(row++, 1).Value("Struck through").Strikethrough();
            sheet.Cell(row++, 1).Value("Georgia 20 pt green").FontFamily("Georgia").FontSize(Pt(20)).Color(Green);
            sheet.Cell(row++, 1).Value("Raised").Superscript();
            sheet.Cell(row, 1).RichText(new ExcelRichTextRun("Red ").Color(Red), new ExcelRichTextRun("bold blue ").Bold().Color(Blue), new ExcelRichTextRun("m"), new ExcelRichTextRun("2").Baseline(OfficeTextBaseline.Superscript));
        });
        sheets.Sheet("XF02", "Fills", "Column A names a pattern and column B shows it in navy on pale blue. Below are two cells with a color blend: gold to red from left to right, and white to blue from top to bottom.", sheet => {
            sheet.ColumnWidth(1, ExcelColumnWidth.Characters(22));
            sheet.ColumnWidth(2, ExcelColumnWidth.Characters(30));
            int row = 4;
            foreach (ExcelPatternType pattern in Enum.GetValues<ExcelPatternType>()) {
                if (pattern == ExcelPatternType.None) continue;
                sheet.Cell(row, 1).Value(pattern.ToString());
                sheet.Cell(row++, 2).FillColor(Pale, pattern, Navy);
            }
            sheet.RowHeight(row, Pt(30)); sheet.RowHeight(row + 1, Pt(30));
            sheet.Cell(row, 1).Value("Blend, level");
            sheet.Cell(row++, 2).GradientFill(Gold, Red, 0);
            sheet.Cell(row, 1).Value("Blend, downwards");
            sheet.Cell(row, 2).GradientFill(White, Blue, 90);
        });
        sheets.Sheet("XF03", "Borders", "Every second row has a box in the line style that column A names. The last box is red with two diagonal lines (a cross).", sheet => {
            sheet.ColumnWidth(1, ExcelColumnWidth.Characters(22));
            int row = 4;
            foreach (ExcelBorderStyle style in Enum.GetValues<ExcelBorderStyle>()) {
                if (style == ExcelBorderStyle.None) continue;
                sheet.Cell(row, 1).Value(style.ToString());
                sheet.Cell(row, 3).Value("Box").Border(style, Navy);
                row += 2;
            }
            sheet.Cell(row, 1).Value("Diagonal");
            sheet.Cell(row, 3).Border(ExcelBorderStyle.Medium, Red).DiagonalBorder(ExcelBorderStyle.Thin, Red);
        });
        sheets.Sheet("XF04", "Alignment", "Each cell in column B places its text as column A says. The wrapped text has several lines, the shrunk text fits in one small line, and the turned texts rise at 45 degrees, rise at 90 degrees, and stand with letters below each other.", sheet => {
            sheet.ColumnWidth(1, ExcelColumnWidth.Characters(24));
            sheet.ColumnWidth(2, ExcelColumnWidth.Characters(28));
            (string Name, Action<ExcelCell> Apply)[] cells = {
                ("Left, top", cell => cell.HorizontalAlignment(ExcelHorizontalAlignment.Left).VerticalAlignment(ExcelVerticalAlignment.Top)),
                ("Center, middle", cell => cell.HorizontalAlignment(ExcelHorizontalAlignment.Center).VerticalAlignment(ExcelVerticalAlignment.Center)),
                ("Right, bottom", cell => cell.HorizontalAlignment(ExcelHorizontalAlignment.Right).VerticalAlignment(ExcelVerticalAlignment.Bottom)),
                ("Repeated to fill", cell => cell.HorizontalAlignment(ExcelHorizontalAlignment.Fill)),
                ("Indented by 4", cell => cell.HorizontalAlignment(ExcelHorizontalAlignment.Left).Indent(4)),
                ("Wrapped", cell => cell.Value("This longer text has to be broken into several lines in its cell").WrapText()),
                ("Shrunk to fit", cell => cell.Value("This longer text has to become small to fit").ShrinkToFit()),
                ("Turned 45", cell => cell.TextRotation(45)), ("Turned 90", cell => cell.TextRotation(90)), ("Letters stacked", cell => cell.TextRotation(255)) };
            for (int index = 0; index < cells.Length; index++) {
                sheet.RowHeight(4 + index, Pt(62));
                sheet.Cell(4 + index, 1).Value(cells[index].Name);
                cells[index].Apply(sheet.Cell(4 + index, 2).Value("Boat").Border(ExcelBorderStyle.Thin, Gray));
            }
        });
        sheets.Sheet("XF05", "Number formats", "Column B shows what column C says: a thousands separator, a percentage, dollars, a red number in brackets, a date, a time, a fraction, scientific notation and a text with a unit. No cell shows #####.", sheet => {
            for (int column = 1; column <= 3; column++) sheet.ColumnWidth(column, ExcelColumnWidth.Characters(26));
            (object Value, string Format, string Look)[] rows = {
                (1234567.891, "#,##0.00", "1,234,567.89"), (0.256, "0.0%", "25.6%"), (1999.5, "$#,##0.00", "$1,999.50"), (-450, "#,##0;[Red](#,##0)", "(450) in red"),
                (new DateTime(2026, 5, 4), "d mmmm yyyy", "4 May 2026"), (new DateTime(2026, 5, 4, 14, 5, 0), "h:mm AM/PM", "2:05 PM"), (2.75, "# ?/?", "2 3/4"), (123456, "0.00E+00", "1.23E+05"), (12, "0 \"tons\"", "12 tons") };
            for (int index = 0; index < rows.Length; index++) {
                sheet.Cell(4 + index, 1).Value(rows[index].Format);
                sheet.Cell(4 + index, 2).Value(rows[index].Value).NumberFormat(rows[index].Format);
                sheet.Cell(4 + index, 3).Value(rows[index].Look);
            }
            sheet.Range("A4:A12").NumberFormat("@"); sheet.Range("C4:C12").NumberFormat("@");
        });
        sheets.Sheet("XF06", "Merged cells and frozen panes", "B4:E6 is one blue cell with centered white text. When the sheet is scrolled down, rows 1 to 3 stay, and when it is scrolled to the right, column A stays.", sheet => {
            sheet.Range("B4:E6").Merge();
            sheet.Range("B4:E6").FillColor(Blue);
            sheet.Cell("B4").Value("One cell").Color(White).HorizontalAlignment(ExcelHorizontalAlignment.Center).VerticalAlignment(ExcelVerticalAlignment.Center);
            for (int row = 8; row < 80; row++) sheet.Cell(row, 1).Value("Row " + row);
            sheet.View.Freeze(3, 1);
        });
        sheets.Sheet("XF07", "Groups, hidden rows and tab color", "The tab is orange. Rows 5 to 7 belong to an open group with a minus sign at the left. Rows 10 to 12 are folded away behind a plus sign. Column D is hidden.", sheet => {
            sheet.TabColor(Orange);
            for (int row = 4; row <= 14; row++) sheet.Cell(row, 1).Value("Row " + row);
            sheet.Cell("C4").Value("Column C"); sheet.Cell("D4").Value("Column D"); sheet.Cell("E4").Value("Column E");
            sheet.GroupRows(5, 7);
            sheet.GroupRows(10, 12, collapsed: true, hidden: true);
            sheet.ColumnHidden(4, true);
        });
        sheets.Sheet("XF08", "View: right to left, no lines", "Column A is at the right edge of the window, there are no gridlines, and the zoom is 150%.", sheet => {
            sheet.View.RightToLeft = true;
            sheet.View.ShowGridlines = false;
            sheet.View.ZoomScale = 150;
        }, fitsPage: true);
    });

    private static void Numbers(ExcelSheet sheet, string column, params double[] values) {
        for (int index = 0; index < values.Length; index++) sheet.Cell($"{column}{4 + index}").Value(values[index]);
    }

    private static void Conditional(LookBook book) => Workbook(book, "excel-conditional-formats.xlsx", (document, sheets) => {
        double[] ten = { 1, 2, 3, 4, 5, 6, 7, 8, 9, 10 };
        double[] signed = { -40, -20, -5, 0, 10, 20, 35, 50, 80, 100 };
        int number = 0;
        void Page(string title, string expected, Action<ExcelSheet> body) => sheets.Sheet($"XD{++number:00}", title, expected, body);
        Page("Color scales", "Column A blends from white (1) to green (10). Column C blends from red (1) over yellow to green (10).", sheet => {
            Numbers(sheet, "A", ten); Numbers(sheet, "C", ten);
            sheet.Range("A4:A13").ConditionalFormat().ColorScale(White, Green);
            sheet.Range("C4:C13").ConditionalFormat().ColorScale(Red, Gold, Green);
        });
        Page("Data bars", "Column A has blue bars, the longest at 10. Column C has bars for negative numbers to the left of a line in red and for positive numbers to the right of it in green. Column E has bars without numbers, solid orange, from right to left.", sheet => {
            foreach (int column in new[] { 1, 3, 5 }) sheet.ColumnWidth(column, ExcelColumnWidth.Characters(26));
            Numbers(sheet, "A", ten); Numbers(sheet, "C", signed); Numbers(sheet, "E", ten);
            sheet.Range("A4:A13").ConditionalFormat().DataBar(Blue);
            sheet.AddConditionalFormattingRule(new ExcelConditionalFormat { Type = ExcelConditionalFormatType.DataBar, Source = ExcelConditionalFormattingSource.Office2010Extension, Range = "C4:C13",
                DataBarColor = Green, DataBarNegativeColor = Red, DataBarNegativeColorSameAsPositive = false, DataBarAxisPosition = ExcelDataBarAxisPosition.Automatic, DataBarAxisColor = Navy, DataBarGradient = true,
                DataBarThresholds = Thresholds() });
            sheet.AddConditionalFormattingRule(new ExcelConditionalFormat { Type = ExcelConditionalFormatType.DataBar, Source = ExcelConditionalFormattingSource.Office2010Extension, Range = "E4:E13",
                DataBarColor = Orange, DataBarGradient = false, DataBarShowValue = false, DataBarDirection = ExcelDataBarDirection.RightToLeft, DataBarThresholds = Thresholds() });
        });
        Page("Icon sets", "Row 4 names an icon set, and below it the numbers 1 to 10 each have an icon from that set. The icon changes in equal steps from the lowest to the highest number.", sheet => {
            int column = 1;
            foreach (ExcelIconSet set in Enum.GetValues<ExcelIconSet>()) {
                if (set == ExcelIconSet.NoIcons) continue;
                sheet.ColumnWidth(column, ExcelColumnWidth.Characters(18));
                sheet.Cell(4, column).Value(set.ToString()).Bold();
                for (int row = 0; row < 10; row++) sheet.Cell(5 + row, column).Value(row + 1);
                if (set is ExcelIconSet.ThreeStars or ExcelIconSet.ThreeTriangles or ExcelIconSet.FiveBoxes) {
                    string[] steps = set == ExcelIconSet.FiveBoxes ? new[] { "0", "20", "40", "60", "80" } : new[] { "0", "33", "67" };
                    sheet.AddConditionalFormattingRule(new ExcelConditionalFormat { Type = ExcelConditionalFormatType.IconSet, Source = ExcelConditionalFormattingSource.Office2010Extension,
                        Range = sheet.Range(5, column, 14, column).Address, IconSet = set,
                        IconSetThresholds = steps.Select(step => new ExcelConditionalIconSetThreshold { Type = ExcelConditionalFormatThresholdType.Percent, Value = step }).ToArray() });
                } else sheet.Range(5, column, 14, column).ConditionalFormat().IconSet(set);
                column++;
            }
            sheet.Cell(17, 1).Value("Icons only, reversed").Bold();
            for (int row = 0; row < 10; row++) sheet.Cell(18 + row, 1).Value(row + 1);
            sheet.Range("A18:A27").ConditionalFormat().IconSet(ExcelIconSet.ThreeTrafficLights1, showValue: false, reverseIconOrder: true);
        });
        Page("Rules for values", "Gold cells: A greater than 7, C between 3 and 5, E the top three, G the bottom 20%, I above the average, K only the numbers that appear twice (2 and 6), M only the numbers that appear once.", sheet => {
            foreach (string column in new[] { "A", "C", "E", "G", "I" }) Numbers(sheet, column, ten);
            double[] twice = { 1, 2, 2, 3, 4, 5, 6, 6, 7, 8 };
            Numbers(sheet, "K", twice); Numbers(sheet, "M", twice);
            sheet.Range("A4:A13").ConditionalFormat().CellIs(ExcelConditionalFormattingOperator.GreaterThan, "7", fillColor: Gold);
            sheet.Range("C4:C13").ConditionalFormat().CellIs(ExcelConditionalFormattingOperator.Between, "3", "5", Gold);
            sheet.Range("E4:E13").ConditionalFormat().TopBottom(3, fillColor: Gold);
            sheet.Range("G4:G13").ConditionalFormat().TopBottom(20, bottom: true, percent: true, fillColor: Gold);
            sheet.Range("I4:I13").ConditionalFormat().AboveAverage(fillColor: Gold);
            sheet.Range("K4:K13").ConditionalFormat().DuplicateValues(Gold);
            sheet.Range("M4:M13").ConditionalFormat().UniqueValues(Gold);
        });
        Page("Rules for text and formulas", "Column A: the two names with \"boat\" are gold. Column C: the names that begin with S are gold. Columns E to G: the whole row is gold where Tons is over 100, with bold red text.", sheet => {
            string[] names = { "Rowboat", "Skiff", "Sailboat", "Barge", "Schooner" };
            int[] tons = { 5, 120, 80, 400, 95 };
            for (int column = 1; column <= 7; column++) sheet.ColumnWidth(column, ExcelColumnWidth.Characters(14));
            for (int index = 0; index < 5; index++) {
                sheet.Cell(4 + index, 1).Value(names[index]); sheet.Cell(4 + index, 3).Value(names[index]);
                sheet.Cell(4 + index, 5).Value(names[index]); sheet.Cell(4 + index, 6).Value(tons[index]); sheet.Cell(4 + index, 7).Value("ready");
            }
            sheet.Range("A4:A8").ConditionalFormat().Text(ExcelConditionalFormatType.ContainsText, "boat", Gold);
            sheet.Range("C4:C8").ConditionalFormat().Text(ExcelConditionalFormatType.BeginsWith, "S", Gold);
            sheet.AddConditionalFormattingRule(new ExcelConditionalFormat { Type = ExcelConditionalFormatType.Expression, Range = "E4:G8", Formulas = new[] { "$F4>100" }, DifferentialFillColor = Gold, DifferentialFontColor = Red, DifferentialFontBold = true });
        });
    });

    private static ExcelConditionalFormatThreshold[] Thresholds() => new[] {
        new ExcelConditionalFormatThreshold { Type = ExcelConditionalFormatThresholdType.AutoMinimum }, new ExcelConditionalFormatThreshold { Type = ExcelConditionalFormatThresholdType.AutoMaximum } };

    private static readonly string[] Boats = { "Osprey", "Lantern", "Marlin", "Heron", "Juniper", "Comet" };

    private static void Cargo(ExcelSheet sheet, int firstRow, int firstColumn, int rows = 6) {
        string[] headers = { "Boat", "Cargo", "Tons", "Price" };
        for (int column = 0; column < 4; column++) sheet.Cell(firstRow, firstColumn + column).Value(headers[column]);
        for (int row = 0; row < rows; row++) {
            sheet.Cell(firstRow + 1 + row, firstColumn).Value(Boats[row % 6]);
            sheet.Cell(firstRow + 1 + row, firstColumn + 1).Value(row % 2 == 0 ? "Timber" : "Grain");
            sheet.Cell(firstRow + 1 + row, firstColumn + 2).Value(50 + row * 35 % 160);
            sheet.Cell(firstRow + 1 + row, firstColumn + 3).Value(3.5 + row);
        }
    }

    private static void Tables(LookBook book) => Workbook(book, "excel-tables.xlsx", (document, sheets) => {
        int name = 0;
        sheets.Sheet("XT01", "Table styles", "Nine tables. Each has the style its name says: three light ones (lines and pale bands), three medium ones (dark header with white text, bands), three dark ones (dark cells). Every header cell has a filter button.", sheet => {
            ExcelTableStyle[] styles = { ExcelTableStyle.TableStyleLight1, ExcelTableStyle.TableStyleLight9, ExcelTableStyle.TableStyleLight16, ExcelTableStyle.TableStyleMedium2, ExcelTableStyle.TableStyleMedium10,
                ExcelTableStyle.TableStyleMedium17, ExcelTableStyle.TableStyleDark1, ExcelTableStyle.TableStyleDark3, ExcelTableStyle.TableStyleDark9 };
            for (int column = 1; column <= 14; column++) sheet.ColumnWidth(column, ExcelColumnWidth.Characters(14));
            for (int index = 0; index < styles.Length; index++) {
                int row = 4 + index / 3 * 10, column = 1 + index % 3 * 5;
                sheet.Cell(row, column).Value(styles[index].ToString()).Bold();
                Cargo(sheet, row + 1, column);
                sheet.AddTable(sheet.Range(row + 1, column, row + 7, column + 3).Address, name: "Styles" + ++name, style: styles[index]);
            }
        });
        sheets.Sheet("XT02", "Table options and totals", "The left table has bold first and last columns, no row bands but column bands, and a total row with the sum of Tons (665) and the average price (6). The right table has no filter buttons.", sheet => {
            foreach (int column in new[] { 1, 2, 3, 4, 7, 8, 9, 10 }) sheet.ColumnWidth(column, ExcelColumnWidth.Characters(14));
            Cargo(sheet, 4, 1);
            ExcelTable table = sheet.AddTable("A4:D10", name: "WithTotals", style: ExcelTableStyle.TableStyleMedium2);
            table.FirstColumn = true; table.LastColumn = true; table.BandedRows = false; table.BandedColumns = true;
            table.Totals(new Dictionary<string, ExcelTableTotalsFunction> { ["Tons"] = ExcelTableTotalsFunction.Sum, ["Price"] = ExcelTableTotalsFunction.Average });
            Cargo(sheet, 4, 7);
            sheet.AddTable("G4:J10", name: "NoButtons", style: ExcelTableStyle.TableStyleMedium7, includeAutoFilter: false);
        });
        sheets.Sheet("XT03", "Sparklines", "Column G has small charts in the cells: a blue line with markers, a line with a red highest and a green lowest point, columns with negative ones in red, and win/loss blocks above and below the middle.", sheet => {
            sheet.ColumnWidth(7, ExcelColumnWidth.Characters(30));
            double[,] values = { { 3, 5, 4, 8, 7, 9 }, { 3, 9, 4, 1, 7, 6 }, { 5, -3, 4, -6, 7, 2 }, { 1, -1, 1, 1, -1, 1 } };
            for (int row = 0; row < 4; row++) { sheet.RowHeight(4 + row, Pt(32)); for (int column = 0; column < 6; column++) sheet.Cell(4 + row, 1 + column).Value(values[row, column]); }
            sheet.AddSparklines("A4:F4", "G4", ExcelSparklineType.Line, displayMarkers: true, seriesColor: Blue, markersColor: Blue);
            sheet.AddSparklines("A5:F5", "G5", ExcelSparklineType.Line, displayHighLow: true, seriesColor: Gray, highColor: Red, lowColor: Green);
            sheet.AddSparklines("A6:F6", "G6", ExcelSparklineType.Column, displayNegative: true, displayAxis: true, seriesColor: Blue, negativeColor: Red);
            sheet.AddSparklines("A7:F7", "G7", ExcelSparklineType.Stacked, displayNegative: true, seriesColor: Blue, negativeColor: Red);
        });
        sheets.Sheet("XT04", "Drop-down lists and input messages", "A4 has a list button with Low, Normal, High. When B4 is selected, a yellow note \"Tons: 1 to 500\" appears, and 900 is refused.", sheet => {
            foreach (int column in new[] { 1, 2 }) sheet.ColumnWidth(column, ExcelColumnWidth.Characters(14));
            sheet.Cell("A4").Value("Normal"); sheet.Cell("B4").Value(120);
            sheet.Range("A4").Validation().List("Low", "Normal", "High");
            sheet.Range("B4").Validation().WholeNumber(ExcelDataValidationOperator.Between, 1, 500, errorTitle: "Tons", errorMessage: "1 to 500, please");
            sheet.SetDataValidationMessages("B4", new ExcelDataValidationMessageOptions { PromptTitle = "Tons", Prompt = "1 to 500", ErrorTitle = "Tons", Error = "1 to 500, please" });
        });
        sheets.Sheet("XT05", "Comments and links", "A4 has a red corner, and its yellow note by Robin Vale appears on hover. A5 has a purple mark with a threaded comment and one reply. A6 is a blue underlined link.", sheet => {
            sheet.Cell("A4").Value("Note"); sheet.Cell("A5").Value("Thread");
            sheet.AddComment("A4", "Check the berth number.", "Robin Vale");
            ExcelThreadedCommentResult first = sheet.AddThreadedComment("A5", "Is this final?", "Robin Vale");
            sheet.AddThreadedComment("A5", "Yes.", "Sam Reed", first.Id);
            sheet.AddHyperlink("A6", new Uri("https://example.com/harbour"), new ExcelHyperlinkOptions { Display = "Harbour rules" });
        });
        sheets.Sheet("XT06", "Slicer for a table", "A table with twelve rows, and to its right a box titled Cargo with the buttons Grain and Timber. A click on a button filters the table.", sheet => {
            foreach (int column in new[] { 1, 2, 3, 4 }) sheet.ColumnWidth(column, ExcelColumnWidth.Characters(14));
            Cargo(sheet, 4, 1, 12);
            sheet.AddTable("A4:D16", name: "SlicerTable", style: ExcelTableStyle.TableStyleMedium2);
            document.AddSlicer("SlicerTable", "Cargo", sheet.Name, new ExcelSlicerViewOptions { Caption = "Cargo", Row = 4, Column = 7, Width = Cm(5), Height = Cm(5) });
        });
    });

    private static void Pivots(LookBook book) => Workbook(book, "excel-pivots.xlsx", (document, sheets) => {
        ExcelSheet source = document.AddSheet("Data");
        string[] headers = { "Date", "Port", "Cargo", "Tons" };
        for (int column = 0; column < 4; column++) source.Cell(1, column + 1).Value(headers[column]).Bold();
        string[] ports = { "Alder", "Birch", "Cedar" }, cargo = { "Grain", "Salt", "Timber" };
        for (int row = 0; row < 90; row++) {
            source.Cell(row + 2, 1).Value(new DateTime(2025, 1, 5).AddDays(row * 8)).NumberFormat("yyyy-mm-dd");
            source.Cell(row + 2, 2).Value(ports[row % 3]);
            source.Cell(row + 2, 3).Value(cargo[row / 3 % 3]);
            source.Cell(row + 2, 4).Value(20 + row * 7 % 90);
        }
        source.ColumnWidth(1, ExcelColumnWidth.Characters(14));
        int number = 0;
        void Page(string title, string expected, Action<ExcelSheet, string> body) => sheets.Sheet($"XP{++number:00}", title, expected, sheet => {
            for (int column = 1; column <= 6; column++) sheet.ColumnWidth(column, ExcelColumnWidth.Characters(16));
            body(sheet, "Pivot" + number);
        });
        ExcelPivotTable Pivot(ExcelSheet sheet, string cell, ExcelPivotTableOptions options) => sheet.AddPivotTable(source, "A1:D91", cell, options);
        ExcelPivotDataField Tons(ExcelPivotShowDataAs? show = null, string? name = null) => new("Tons", ExcelPivotDataFunction.Sum, name ?? "Sum of Tons", numberFormat: show == null ? "#,##0" : "0.0%", showDataAs: show);
        const string filled = " All number cells are filled when the file opens.";
        Page("Pivot table, compact", "Ports with their cargo indented below in one column, Tons beside them, subtotals per port and a grand total. Blue header (style Medium 9)." + filled, (sheet, name) =>
            Pivot(sheet, "A4", new ExcelPivotTableOptions { Name = name, RowFields = new[] { "Port", "Cargo" }, DataFields = new[] { Tons() }, PivotStyleName = "PivotStyleMedium9", Layout = ExcelPivotLayout.Compact }));
        Page("Pivot table, tabular", "Port in the first and Cargo in the second column, side by side, with a subtotal line per port." + filled, (sheet, name) =>
            Pivot(sheet, "A4", new ExcelPivotTableOptions { Name = name, RowFields = new[] { "Port", "Cargo" }, DataFields = new[] { Tons() }, Layout = ExcelPivotLayout.Tabular }));
        Page("Pivot table with columns and a filter", "A filter line \"Port (All)\" above, and below it the three cargo names down the left side with Tons beside them and a grand total." + filled, (sheet, name) =>
            Pivot(sheet, "A6", new ExcelPivotTableOptions { Name = name, RowFields = new[] { "Cargo" }, PageFields = new[] { "Port" }, DataFields = new[] { Tons() } }));
        Page("Pivot cross table with percentages", "Ports down the left, cargo names along the top, and in the cells percentages of the grand total. The cell at the bottom right is 100.0%." + filled, (sheet, name) =>
            Pivot(sheet, "A4", new ExcelPivotTableOptions { Name = name, RowFields = new[] { "Port" }, ColumnFields = new[] { "Cargo" }, DataFields = new[] { Tons(ExcelPivotShowDataAs.PercentOfTotal, "Share") }, PivotStyleName = "PivotStyleDark3" }));
        Page("Pivot grouped by date", "Rows for the years 2025 and 2026 with months below each, not single days." + filled, (sheet, name) =>
            Pivot(sheet, "A4", new ExcelPivotTableOptions { Name = name, RowFields = new[] { "Date" }, DataFields = new[] { Tons() }, Groupings = new[] { ExcelPivotGrouping.DateHierarchy("Date", ExcelPivotGroupBy.Months, ExcelPivotGroupBy.Years) } }));
        Page("Pivot with slicer", "A pivot table with three ports, and to its right a green box titled Cargo with the buttons Grain, Salt, Timber. A click filters the pivot table.", (sheet, name) => {
            Pivot(sheet, "A4", new ExcelPivotTableOptions { Name = name, RowFields = new[] { "Port" }, DataFields = new[] { Tons() } });
            document.AddSlicer(name, "Cargo", sheet.Name, new ExcelSlicerViewOptions { Caption = "Cargo", Row = 4, Column = 5, Width = Cm(5), Height = Cm(5), Style = "SlicerStyleDark6" });
        });
        Page("Pivot with timeline", "A pivot table with three ports, and to its right a box titled Date with a bar of months of 2025 and 2026 that can be selected.", (sheet, name) => {
            Pivot(sheet, "A4", new ExcelPivotTableOptions { Name = name, RowFields = new[] { "Port" }, DataFields = new[] { Tons() } });
            document.AddPivotTimeline(name, "Date", sheet.Name, new ExcelTimelineViewOptions { Caption = "Date", Row = 4, Column = 5, Level = ExcelTimelineLevel.Month });
        });
        Page("Pivot chart", "A pivot table with three ports and beside it a column chart with the same three numbers and gray field buttons.", (sheet, name) => {
            Pivot(sheet, "A4", new ExcelPivotTableOptions { Name = name, RowFields = new[] { "Port" }, DataFields = new[] { Tons() } });
            var chart = At("Tons per port", 4, 5);
            chart.PivotTableName = name;
            sheet.AddChart(OfficeChartType.ColumnClustered, "A4:B7", chart);
        });
    });

    private static void Drawings(LookBook book) => Workbook(book, "excel-drawings.xlsx", (document, sheets) => {
        sheets.Sheet("XS01", "Shapes", "Eight shapes with centered text, each the shape its text says. The last one is turned by 20 degrees.", sheet => {
            OfficePresetShapeType[] types = { OfficePresetShapeType.Rectangle, OfficePresetShapeType.RoundRectangle, OfficePresetShapeType.Ellipse, OfficePresetShapeType.Diamond, OfficePresetShapeType.RightArrow,
                OfficePresetShapeType.Cloud, OfficePresetShapeType.Star5, OfficePresetShapeType.Hexagon };
            for (int index = 0; index < types.Length; index++)
                sheet.AddShape(4 + index / 4 * 9, 1 + index % 4 * 3, new ExcelShapeOptions { ShapeType = types[index], Width = Cm(4), Height = Cm(3), Text = types[index].ToString(), Fill = OfficeShapeFill.Solid(Pale),
                    StrokeColor = Navy, StrokeWidth = Pt(1.5), TextAlignment = OfficeAlignment.Center, TextVerticalAlignment = OfficeTextVerticalAlignment.Center, Rotation = index == 7 ? 20 : 0 });
        });
        sheets.Sheet("XS02", "Shape fills and text", "Four rectangles: a blend from gold to red, a checked pattern in navy, a picture as the fill, and white text with one bold word that runs from top to bottom on blue.", sheet => {
            OfficeShapeFill[] fills = { OfficeShapeFill.LinearGradient(0, Gold, Red), OfficeShapeFill.Patterned(OfficePresetPatternType.LargeCheckerBoard, Navy, White), OfficeShapeFill.Picture(Picture(), "image/png"), OfficeShapeFill.Solid(Blue) };
            for (int index = 0; index < 4; index++) sheet.AddShape(4, 1 + index * 3, index < 3
                ? new ExcelShapeOptions { Width = Cm(4), Height = Cm(4), Fill = fills[index], StrokeColor = Navy, StrokeDashStyle = OfficeStrokeDashStyle.Dash }
                : new ExcelShapeOptions { Width = Cm(4), Height = Cm(4), Fill = fills[index], TextDirection = OfficeDrawingTextDirection.Vertical,
                    TextRuns = new[] { new ExcelRichTextRun("Harbour ").Color(White), new ExcelRichTextRun("log").Bold().Color(White) } });
        });
        sheets.Sheet("XS03", "Connectors and groups", "A straight blue arrow and an elbow arrow connect three boxes: Start to Check, and Check to End. The orange and green box at the bottom move together when one is dragged.", sheet => {
            ExcelShape Box(int row, int column, string text, OfficeColor color) => sheet.AddShape(row, column, new ExcelShapeOptions { Width = Cm(3), Height = Cm(1.5), Text = text, Fill = OfficeShapeFill.Solid(color), TextAlignment = OfficeAlignment.Center });
            ExcelShape start = Box(5, 1, "Start", Pale), check = Box(5, 5, "Check", Pale), end = Box(12, 8, "End", Pale);
            sheet.AddConnector(start, check, new ExcelConnectorOptions { Kind = OfficeConnectorKind.Straight, StrokeColor = Blue, StrokeWidth = Pt(2), EndArrow = OfficeLineMarkerKind.Triangle });
            sheet.AddConnector(check, end, new ExcelConnectorOptions { Kind = OfficeConnectorKind.Elbow, StrokeColor = Blue, StrokeWidth = Pt(2), EndArrow = OfficeLineMarkerKind.Triangle });
            sheet.GroupShapes(new[] { Box(18, 1, "One", Orange), Box(18, 4, "Two", Green) }, "Pair");
        });
        sheets.Sheet("XS04", "Pictures", $"Three pictures ({PictureLook}): one at its own size, one stretched over F4:H10, one turned by 15 degrees. Cell A24 holds a fourth picture inside the cell.", sheet => {
            sheet.AddImage(4, 1, Picture(), new ExcelImageOptions { Width = Cm(6), Height = Cm(3.75) });
            sheet.AddImage("F4:H10", Picture());
            sheet.AddImage(13, 2, Picture(), new ExcelImageOptions { Width = Cm(6), Height = Cm(3.75), Rotation = 15 });
            sheet.RowHeight(24, Pt(60));
            sheet.SetInCellImage(24, 1, Picture());
        });
    });

    private static void Printing(LookBook book) => Workbook(book, "excel-print.xlsx", (document, sheets) => {
        void Rows(ExcelSheet sheet, int count) {
            for (int column = 0; column < 6; column++) sheet.Cell(3, column + 1).Value("Column " + (column + 1)).Bold();
            for (int row = 4; row < 4 + count; row++) for (int column = 1; column <= 6; column++) sheet.Cell(row, column).Value(row * column);
        }
        sheets.Sheet("XH01", "Print: header, footer and picture", "In the print preview: the small four-colored picture at the top left, \"Harbour log\" in bold in the middle, the sheet name at the right, and \"Page 1 of N\" at the bottom.", sheet => {
            Rows(sheet, 30);
            ExcelSheetPageSetup setup = sheet.PageSetup;
            setup.Margins(OfficeLength.Inches(0.7), OfficeLength.Inches(0.7), OfficeLength.Inches(1.2), OfficeLength.Inches(0.75));
            setup.Header.Left.Image(Picture(64, 40), Pt(64), Pt(40));
            setup.Header.Center.Text = "&BHarbour log";
            setup.Header.Right.Text = "&A";
            setup.Footer.Center.Text = "Page &P of &N";
        }, fitsPage: true);
        sheets.Sheet("XH02", "Print: landscape, titles, lines", "In the print preview: landscape pages with gridlines, row numbers and column letters. Row 3 with the column names is at the top of every page. The first page break comes after row 20.", sheet => {
            Rows(sheet, 90);
            ExcelSheetPageSetup setup = sheet.PageSetup;
            setup.Orientation = OfficePageOrientation.Landscape;
            setup.PrintTitles(3, 3);
            setup.PrintGridLines = true;
            setup.PrintHeadings = true;
            sheet.AddManualRowPageBreak(20);
        }, fitsPage: true);
        sheets.Sheet("XH03", "Print: fit to width, print area", "In the print preview: only A3:F40, centered between left and right, on one page. The first page header reads FIRST.", sheet => {
            Rows(sheet, 90);
            ExcelSheetPageSetup setup = sheet.PageSetup;
            setup.PrintArea = "A3:F40";
            setup.FitToWidth = 1; setup.FitToHeight = 1;
            setup.HorizontalCentered = true;
            setup.DifferentFirstPage = true;
            setup.FirstPageHeader.Center.Text = "FIRST";
            setup.Header.Center.Text = "OTHER";
        });
        sheets.Sheet("XH04", "Print: picture as watermark", "In the print preview and in Page Layout view: a large picture from the header behind the numbers.", sheet => {
            Rows(sheet, 30);
            sheet.PageSetup.Header.Center.Image(Picture(), Pt(400), Pt(250));
        }, fitsPage: true);
    });
}
