using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public class ExcelWorkbookWriterFormulaTests {
    [Fact]
    public void WriterFormulasAreStoredAndCalculatedLikeCellFormulas() {
        string[] formulas = { "=A2*2", "IF(A2>1,\"<a & b>\",\"ż\")", "=XLOOKUP(2,A2:A3,A2:A3)", "=SUM(MAP({1,4},SQRT))" };
        using var streamed = new MemoryStream();
        using (var writer = ExcelDocument.CreateWriter(streamed, new ExcelWriterOptions { LeaveOpen = true, CreateTable = true })) {
            writer.WriteTable("Data", new[] { 1, 2 }, new[] { "Value", "Double", "Text", "Found", "Roots" }, (row, value) => {
                row.Write(value);
                foreach (string formula in formulas) row.WriteFormula(formula);
            });
        }

        using var edited = new MemoryStream();
        using (var document = ExcelDocument.Create()) {
            ExcelSheet sheet = document.AddSheet("Data");
            for (int column = 0; column < formulas.Length; column++) sheet.Cell(2, column + 2).Formula(formulas[column]);
            document.Save(edited);
        }

        Assert.Equal(StoredFormulas(edited, 2), StoredFormulas(streamed, 2));

        streamed.Position = 0;
        using var loaded = ExcelDocument.Load(streamed);
        loaded.Calculate();
        ExcelSheet data = loaded.Sheets[0];
        Assert.Equal(2d, data.Cell("B2").GetValue<double>());
        Assert.Equal("ż", data.Cell("C2").GetValue<string>());
        Assert.Equal(2d, data.Cell("D3").GetValue<double>());
        Assert.Equal(3d, data.Cell("E2").GetValue<double>());
    }

    [Theory]
    [InlineData(ExcelFileFormat.Xlsx, "=SEQUENCE(3)")]
    [InlineData(ExcelFileFormat.Xlsx, "=UNIQUE(A2:A4)*2")]
    [InlineData(ExcelFileFormat.Xlsx, "=[Other.xlsx]Sheet1!A1")]
    [InlineData(ExcelFileFormat.Xlsb, "=SEQUENCE(3)")]
    public void UnsupportedWriterFormulaKeepsTheRowPosition(ExcelFileFormat format, string formula) {
        using var output = new MemoryStream();
        using (var writer = ExcelDocument.CreateWriter(output, new ExcelWriterOptions { Format = format, LeaveOpen = true })) {
            writer.WriteTable("Data", new[] { 1 }, new[] { "First", "Second" }, (row, value) => {
                row.Write(value);
                Assert.Throws<NotSupportedException>(() => row.WriteFormula(formula));
                row.Write(5);
            });
        }

        using var reader = ExcelDocument.OpenReader(output.ToArray());
        Assert.True(reader.Read());
        Assert.Equal(5d, reader.GetDouble(1));
    }

    [Theory]
    [InlineData(ExcelFileFormat.Xlsb)]
    [InlineData(ExcelFileFormat.Xls)]
    public void BinaryWriterFormulasAreStoredAndCalculatedLikeCellFormulas(ExcelFileFormat format) {
        // IFERROR and EDATE are stored by name in XLS, TEXTJOIN in both formats, and Totals is written after the formulas that read it.
        string[] formulas = { "=A2*2", "IF(A2>1,\"<a & b>\",\"ż\")", "=IFERROR(1/0,7)", "=EDATE(A2,1)", "=TEXTJOIN(\"-\",TRUE,A2:A3)",
            "='Year totals'!A2+Data!A3", "=SUM('Data:Year totals'!A2)", "=SUM({1,2;3,4})", "=#REF!+1", "=IF('Year totals'!A2>'Year totals'!A3,Data!A2,-Data!A3)",
            "=Cafe\u0301!A2", "='#REF'!A2" };
        // Only XLSB can store a function handed over by name.
        if (format == ExcelFileFormat.Xlsb) formulas = formulas.Append("=SUM(MAP({1,4},SQRT))").ToArray();
        string[] headers = new[] { "Value" }.Concat(formulas.Select((_, index) => "F" + index)).ToArray();
        var options = new ExcelWriterOptions { Format = format, LeaveOpen = true };
        using var streamed = new MemoryStream();
        using (var writer = ExcelDocument.CreateWriter(streamed, options)) {
            writer.WriteTable("Data", new[] { 1, 2 }, headers, (row, value) => {
                row.Write(value);
                foreach (string formula in formulas) row.WriteFormula(formula);
            });
            foreach (string name in new[] { "Year totals", "Cafe\u0301", "#REF" })
                writer.WriteTable(name, new[] { 40 }, new[] { "Total" }, (row, value) => row.Write(value));
        }

        using var edited = new MemoryStream();
        using (var document = ExcelDocument.Create()) {
            ExcelSheet sheet = document.AddSheet("Data");
            foreach (string name in new[] { "Year totals", "Cafe\u0301", "#REF" }) document.AddSheet(name).Cell("A2").Value(40);
            for (int column = 0; column < formulas.Length; column++) sheet.Cell(2, column + 2).Formula(formulas[column]);
            document.Save(edited, new ExcelSaveOptions { Format = format });
        }

        streamed.Position = edited.Position = 0;
        using var loaded = ExcelDocument.Load(streamed);
        using var expected = ExcelDocument.Load(edited);
        for (int column = 2; column <= headers.Length; column++) {
            string? formula = expected.Sheets[0].Cell(2, column).GetValue().Formula;
            Assert.False(string.IsNullOrEmpty(formula));
            Assert.Equal(formula, loaded.Sheets[0].Cell(2, column).GetValue().Formula);
        }

        loaded.Calculate();
        ExcelSheet data = loaded.Sheets[0];
        Assert.Equal(2d, data.Cell("B2").GetValue<double>());
        Assert.Equal(7d, data.Cell("D2").GetValue<double>());
        Assert.Equal(32d, data.Cell("E2").GetValue<double>());
        Assert.Equal("1-2", data.Cell("F2").GetValue<string>());
        Assert.Equal(42d, data.Cell("G2").GetValue<double>());
        Assert.Equal(41d, data.Cell("H2").GetValue<double>());
        if (format == ExcelFileFormat.Xlsb) Assert.Equal(3d, data.Cell(2, headers.Length).GetValue<double>());
    }

    [Theory]
    [InlineData(ExcelFileFormat.Xlsb, "=Other!A1*UnknownRate")]
    [InlineData(ExcelFileFormat.Xls, "=Other!A1*UnknownRate")]
    [InlineData(ExcelFileFormat.Xls, "=Other!A2147483648")]
    public void FormulaTheFormatCannotStoreFollowsTheLossPolicy(ExcelFileFormat format, string formula) {
        using var refused = new MemoryStream();
        using (var writer = ExcelDocument.CreateWriter(refused, new ExcelWriterOptions { Format = format, LeaveOpen = true })) {
            writer.WriteTable("Data", new[] { 1 }, new[] { "First", "Second" }, (row, value) => {
                row.Write(value);
                OfficeConversionReport refusal = Assert.Throws<OfficeConversionException>(() => row.WriteFormula(formula)).Report;
                Assert.Equal("B2", Assert.Single(refusal.Diagnostics).Details!["cells"]);
                row.Write(5);
                Assert.Throws<InvalidOperationException>(() => row.WriteFormula("=Other!A1"));
            });
        }
        using (var reader = ExcelDocument.OpenReader(refused.ToArray())) {
            Assert.True(reader.Read());
            Assert.Equal(5d, reader.GetDouble(1));
        }

        OfficeConversionReport? report = null;
        using var accepted = new MemoryStream();
        var options = new ExcelWriterOptions { Format = format, LeaveOpen = true, LossPolicy = OfficeLossPolicy.Report, OnReport = value => report = value };
        using (var writer = ExcelDocument.CreateWriter(accepted, options)) {
            writer.WriteTable("Data", new[] { 1, 2 }, new[] { "First", "Second" }, (row, value) => row.WriteFormula(formula).Write(value));
        }
        OfficeDiagnostic loss = Assert.Single(report!.Diagnostics);
        Assert.Equal(OfficeConversionLossKind.Omission, loss.LossKind);
        Assert.Equal("A2, A3", loss.Details!["cells"]);
        accepted.Position = 0;
        using var loaded = ExcelDocument.Load(accepted);
        Assert.True(loaded.Sheets[0].Cell("A2").GetValue().IsBlank);
        Assert.Equal(2d, loaded.Sheets[0].Cell("B3").GetValue<double>());
    }

    [Theory]
    [InlineData(ExcelFileFormat.Xlsb)]
    [InlineData(ExcelFileFormat.Xls)]
    public void FormulaForAWorksheetThatWasNeverWrittenFollowsTheLossPolicy(ExcelFileFormat format) {
        void Write(MemoryStream output, OfficeLossPolicy policy) {
            using var writer = ExcelDocument.CreateWriter(output, new ExcelWriterOptions { Format = format, LeaveOpen = true, LossPolicy = policy });
            writer.WriteTable("Data", new[] { 1 }, new[] { "First" }, (row, _) => row.WriteFormula("=Missing!A1+Data!B1"));
        }

        using var refused = new MemoryStream();
        OfficeConversionException refusal = Assert.Throws<OfficeConversionException>(() => Write(refused, OfficeLossPolicy.Fail));
        Assert.Contains("Missing", refusal.Message);
        Assert.True(refusal.Report.HasLoss);

        using var accepted = new MemoryStream();
        Write(accepted, OfficeLossPolicy.Report);
        accepted.Position = 0;
        using var loaded = ExcelDocument.Load(accepted);
        string formula = loaded.Sheets[0].Cell("A2").GetValue().Formula!.Replace("'", string.Empty);
        Assert.Contains("#REF!", formula);
        Assert.Contains("Data!B1", formula);
    }

    [Fact]
    public void XlsFormulaBeyondTheReferenceTableIsLeftOut() {
        string[] names = Enumerable.Range(0, 53).Select(index => "S" + index).ToArray();
        string[] formulas = names.SelectMany((first, index) => names.Skip(index).Select(last => $"=SUM({first}:{last}!A2)")).Take(1371).ToArray();
        OfficeConversionReport? report = null;
        using var output = new MemoryStream();
        var options = new ExcelWriterOptions { Format = ExcelFileFormat.Xls, LeaveOpen = true, LossPolicy = OfficeLossPolicy.Report, OnReport = value => report = value };
        using (var writer = ExcelDocument.CreateWriter(output, options)) {
            writer.WriteTable("Data", formulas, new[] { "Total" }, (row, formula) => row.WriteFormula(formula));
            foreach (string name in names) writer.WriteTable(name, new[] { 1 }, new[] { "Value" }, (row, value) => row.Write(value));
        }

        Assert.Equal("A1372", Assert.Single(report!.Diagnostics).Details!["cells"]);
        output.Position = 0;
        using var loaded = ExcelDocument.Load(output);
        Assert.Equal(formulas[1369].TrimStart('='), loaded.Sheets[0].Cell("A1371").GetValue().Formula!.TrimStart('=').Replace("'", string.Empty));
    }

    // The DBCELL record has two bytes for the distance between the first cells of neighbouring rows.
    [Theory]
    [InlineData(true, false)]
    [InlineData(false, false)]
    [InlineData(false, true)]
    public void XlsRowsLongerThan64KilobytesKeepTheirCells(bool formulas, bool edited) {
        const int rows = 34, columns = 256;
        string text = new('ż', 255);
        string[] headers = Enumerable.Range(1, columns).Select(column => "C" + column).ToArray();
        using var output = new MemoryStream();
        if (edited) {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            for (int row = 2; row <= 4; row++)
                for (int column = 1; column <= columns; column++) sheet.Cell(row, column).Formula("\"" + text + "\"&" + row);
            document.Save(output, new ExcelSaveOptions { Format = ExcelFileFormat.Xls });
        } else {
            using var writer = ExcelDocument.CreateWriter(output, new ExcelWriterOptions { Format = ExcelFileFormat.Xls, LeaveOpen = true });
            writer.WriteTable("Data", Enumerable.Range(2, rows - 1), headers, (row, number) => {
                for (int column = 0; column < columns; column++) {
                    if (formulas) row.WriteFormula("=\"" + text + "\"&" + number);
                    else row.Write(column == 0 ? number.ToString() : text);
                }
            });
        }

        output.Position = 0;
        using (var loaded = ExcelDocument.Load(output)) {
            if (formulas || edited) {
                Assert.EndsWith("&4", loaded.Sheets[0].Cell(4, columns).GetValue().Formula);
                return;
            }
            Assert.Equal(text, loaded.Sheets[0].Cell(rows, columns).GetValue<string>());
        }
        using var reader = ExcelDocument.OpenReader(output.ToArray());
        for (int row = 2; row <= rows; row++) {
            Assert.True(reader.Read());
            Assert.Equal(row.ToString(), reader.GetString(0));
        }
        Assert.False(reader.Read());
    }

    [Theory]
    [InlineData(ExcelFileFormat.Xlsx)]
    [InlineData(ExcelFileFormat.Xlsb)]
    [InlineData(ExcelFileFormat.Xls)]
    public void IncrementalTableWritesFormulas(ExcelFileFormat format) {
        using var output = new MemoryStream();
        using (var writer = ExcelDocument.CreateWriter(output, new ExcelWriterOptions { Format = format, LeaveOpen = true })) {
            using ExcelIncrementalTableWriter table = writer.BeginTable("Data");
            table.WriteRow(new[] { "Value", "Double" }, new object?[] { 21, new ExcelCellData(ExcelCellDataKind.Formula, null, "=A2*2") });
            table.WriteRow(new[] { "Double", "Text" }, new object?[] { new ExcelCellData(ExcelCellDataKind.Number, 8d), "=A2*2" });
            table.Complete();
        }

        output.Position = 0;
        using var loaded = ExcelDocument.Load(output);
        loaded.Calculate();
        ExcelSheet data = loaded.Sheets[0];
        Assert.Equal(42d, data.Cell("B2").GetValue<double>());
        Assert.Equal(8d, data.Cell("B3").GetValue<double>());
        Assert.False(data.Cell("C3").GetValue().HasFormula);
        Assert.Equal("=A2*2", data.Cell("C3").GetValue<string>());
    }

    [Fact]
    public void EmptyOrOverlongWriterFormulaKeepsTheRowPosition() {
        using var output = new MemoryStream();
        using (var writer = ExcelDocument.CreateWriter(output, new ExcelWriterOptions { LeaveOpen = true })) {
            writer.WriteTable("Data", new[] { 1 }, new[] { "First", "Second" }, (row, value) => {
                row.Write(value);
                Assert.Throws<ArgumentException>(() => row.WriteFormula("="));
                Assert.Throws<ArgumentException>(() => row.WriteFormula("=" + string.Concat(Enumerable.Repeat("1+", 4096)) + "1"));
                row.Write(5);
            });
        }

        using var reader = ExcelDocument.OpenReader(output.ToArray());
        Assert.True(reader.Read());
        Assert.Equal(5d, reader.GetDouble(1));
    }

    private static string?[] StoredFormulas(MemoryStream workbook, uint row) {
        workbook.Position = 0;
        using var package = SpreadsheetDocument.Open(workbook, false);
        return package.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Row>().Single(item => item.RowIndex?.Value == row)
            .Elements<Cell>().Where(cell => cell.CellFormula != null).Select(cell => cell.OuterXml).ToArray();
    }
}
