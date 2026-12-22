using System.Globalization;
using RecursiveAI.OneDocument;
using RecursiveAI.OneDocument.Spreadsheets;

/// <summary>
/// OneDocument.Spreadsheets' editable workbook model. Its forward-only XLSX writer is measured by the data-reader
/// comparison instead. The package has no column autofit, so that lane does not apply.
/// </summary>
internal static class OneDocumentLanes {
    internal static byte[] Write1M() {
        using Workbook workbook = Workbook.Create();
        Worksheet sheet = DataSheet(workbook);
        for (int column = 0; column < Workloads.LargeHeader.Length; column++) sheet[1, column + 1].SetString(Workloads.LargeHeader[column]);
        for (int i = 1; i <= Workloads.LargeRows; i++) {
            int row = i + 1;
            sheet[row, 1].SetNumber(i);
            sheet[row, 2].SetString(Workloads.LargeName(i));
            sheet[row, 3].SetNumber(Workloads.LargeAmount(i));
            sheet[row, 4].SetBoolean(Workloads.LargeFlag(i));
        }
        return Save(workbook);
    }

    internal static byte[] Styles() {
        using Workbook workbook = Workbook.Create();
        Worksheet sheet = DataSheet(workbook);
        // The style sheet hands out the index of a format, which is then assigned to every cell that uses it.
        var formats = new int[Workloads.StyleCount];
        for (int style = 0; style < formats.Length; style++) {
            (byte r, byte g, byte b) = Workloads.Fill(style);
            int border = Workloads.Border(style);
            formats[style] = workbook.Styles.GetOrAdd(new CellStyleSpec {
                Font = new CellFont { Size = Workloads.FontSize(style), Bold = Workloads.Bold(style), Italic = Workloads.Italic(style) },
                Fill = CellFill.Solid(StyleColor.FromRgb((r << 16) | (g << 8) | b)),
                Border = border == 0 ? new CellBorder() : CellBorder.Box(border == 1 ? BorderLineStyle.Thin : BorderLineStyle.Medium)
            });
        }
        for (int row = 1; row <= Workloads.StyleRows; row++) {
            for (int column = 1; column <= Workloads.StyleColumns; column++) {
                Cell cell = sheet[row, column];
                cell.SetNumber(row * Workloads.StyleColumns + column);
                cell.StyleIndex = formats[Workloads.StyleOf(row, column)];
            }
        }
        return Save(workbook);
    }

    internal static byte[] Merged() {
        using Workbook workbook = Workbook.Create();
        Worksheet sheet = DataSheet(workbook);
        for (int row = 1; row <= Workloads.MergedRows; row++) {
            sheet[row, 1].SetString("Merged " + row.ToString(CultureInfo.InvariantCulture));
            sheet.Merge(Range(row, 1, row, 3));
        }
        return Save(workbook);
    }

    internal static byte[] CfDv() {
        using Workbook workbook = Workbook.Create();
        Worksheet sheet = DataSheet(workbook);
        for (int row = 1; row <= Workloads.RuleRows; row++) {
            sheet[row, 1].SetNumber(row);
            sheet[row, 2].SetNumber(row % 100);
            sheet[row, 3].SetNumber(row % 120);
        }
        int red = workbook.Styles.AddDifferentialFormat(new DifferentialFormat { Fill = CellFill.Solid(StyleColor.FromRgb(0xFF0000)) });
        for (int block = 0; block < Workloads.RuleBlocks; block++) {
            int top = block * 5 + 1;
            sheet.ConditionalFormats.Add(Range(top, 2, top + 4, 2), ConditionalRuleSpec.CellIs("greaterThan", "50", red));
            sheet.Validations.Add(Range(top, 3, top + 4, 3), DataValidationSpec.WholeBetween(1, 100));
        }
        return Save(workbook);
    }

    internal static byte[] NamesTables() {
        using Workbook workbook = Workbook.Create();
        Worksheet sheet = DataSheet(workbook);
        for (int table = 0; table < Workloads.Tables; table++) {
            int top = Workloads.TableTop(table);
            for (int column = 0; column < 4; column++) sheet[top, column + 1].SetString(Workloads.TableHeader[column]);
            for (int row = 1; row <= Workloads.TableRows; row++) {
                for (int column = 1; column <= 4; column++) sheet[top + row, column].SetNumber(table * 1000 + row * 4 + column);
            }
            sheet.Tables.Add("Table" + table.ToString(CultureInfo.InvariantCulture), Range(top, 1, top + Workloads.TableRows, 4));
        }
        for (int name = 1; name <= Workloads.DefinedNames; name++) {
            workbook.Names.Add("Name" + name.ToString(CultureInfo.InvariantCulture), $"Data!$A${name}:$D${name}");
        }
        return Save(workbook);
    }

    internal static byte[] Preserve(byte[] input) {
        using Workbook workbook = Workbook.Open(new MemoryStream(input, writable: false));
        workbook.Sheets[0][Workloads.PreserveRow, Workloads.PreserveColumn].SetString(Workloads.PreserveText);
        return Save(workbook);
    }

    internal static double Recalc(byte[] fixture) {
        using Workbook workbook = Workbook.Open(new MemoryStream(fixture, writable: false));
        Worksheet lookup = workbook.Sheets["Lookup"];
        for (int key = 1; key <= Workloads.LookupRows; key++) lookup[key + 1, 2].SetNumber(Workloads.NewLookupValue(key));
        workbook.Recalculate();
        Worksheet summary = workbook.Sheets["Summary"];
        double total = 0;
        for (int row = 1; row <= Workloads.Categories; row++) total += summary[row, 2].Number;
        return total;
    }

    /// <summary>A created workbook already holds one empty sheet; the other libraries write a single sheet named Data.</summary>
    private static Worksheet DataSheet(Workbook workbook) {
        Worksheet sheet = workbook.Sheets[0];
        sheet.Rename("Data");
        return sheet;
    }

    private static CellRange Range(int firstRow, int firstColumn, int lastRow, int lastColumn) =>
        new CellRange(new CellAddress(firstRow, firstColumn), new CellAddress(lastRow, lastColumn));

    private static byte[] Save(Workbook workbook) {
        var output = new MemoryStream();
        workbook.SaveAs(output, OfficeFormat.Xlsx);
        return output.ToArray();
    }
}
