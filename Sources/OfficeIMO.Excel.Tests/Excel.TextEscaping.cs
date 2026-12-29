using OfficeIMO.Excel.OpenXml;
using System.Data;
using System.Globalization;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Utilities;
using Xunit;

namespace OfficeIMO.Excel.Tests;

public class ExcelTextEscapingTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void PackageWritersRejectInvalidXmlInDirectInlineText(bool standardWriter) {
        foreach (string invalid in new[] { "control\u0001", "surrogate\ud800" }) {
            using var stream = new MemoryStream();
            using var document = ExcelDocument.Create(new MemoryStream());
            var sheet = document.AddSheet("Text");
            sheet.Cell(1, 1).Value("placeholder");
            ExcelGridCell cell = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData()).Single();
            cell.ValueText = null;
            cell.ValueType = ExcelCellValueType.InlineString;
            var inline = cell.GetOrCreateInlineString();
            inline.Append(inline.CreateElement(OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.SpreadsheetML, "t")).SetInnerText(invalid);
            sheet.MarkRequiresSavePreparation();

            Exception? error = Record.Exception(() => document.Save(stream,
                new ExcelSaveOptions { FastPackageWriter = !standardWriter }));
            Assert.True(error is ArgumentException or System.Xml.XmlException, error?.ToString() ?? "Invalid XML was written.");
        }
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void TabularExportPreservesTextAndSanitizesControls(bool sharedStrings, bool cellReferences) {
        const string header = "Notes & <tag> '\"";
        string[] values = Values().ToArray();
        using var table = new DataTable();
        table.Columns.Add(header, typeof(string));
        foreach (string value in values) table.Rows.Add(value);
        using var stream = new MemoryStream();
        if (sharedStrings) {
            using var document = ExcelDocument.Create();
            document.AddSheet("Data & '\"").WriteData(table);
            document.Save(stream);
        }
        else {
            using var writer = ExcelDocument.CreateWriter(stream, new ExcelWriterOptions { IncludeCellReferences = cellReferences, LeaveOpen = true });
            writer.WriteTable("Data & '\"", table);
        }
        stream.Position = 0;
        using var package = SpreadsheetDocument.Open(stream, false);
        WorkbookPart workbook = package.WorkbookPart!;
        string[] strings = workbook.SharedStringTablePart?.SharedStringTable?
            .Elements<SharedStringItem>().Select(item => item.InnerText).ToArray() ?? Array.Empty<string>();
        string[] actual = workbook.WorksheetParts.Single().Worksheet.Descendants<Cell>().Select(cell =>
            cell.DataType?.Value == CellValues.SharedString
                ? strings[int.Parse(cell.CellValue!.Text, CultureInfo.InvariantCulture)]
                : cell.InlineString?.InnerText ?? cell.CellValue?.Text ?? "").ToArray();
        string[] expected = new[] { header }.Concat(values.Select(value =>
            new string(value.Where(c => c >= 0x20 || c == '\t' || c == '\n' || c == '\r').ToArray()))).ToArray();
        Assert.Equal(expected.Select(ExcelSanitizer.EncodeXString), actual);
        Assert.Equal("Data & '\"", workbook.Workbook.Sheets!.Elements<Sheet>().Single().Name!.Value);
        if (cellReferences) {
            stream.Position = 0;
            using var reopened = ExcelDocument.Load(stream);
            for (int row = 1; row <= expected.Length; row++) {
                Assert.True(reopened["Data & '\""].TryGetCellText(row, 1, out string text));
                Assert.Equal(expected[row - 1], text);
            }
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void CellValuesPreserveCarriageReturnsAcrossPackageWriters(bool standardWriter) {
        const string value = "Start\r\nMiddle\rEnd\nTab\tUnicode Łódź 😀 &<>";
        using var stream = new MemoryStream();
        using (var document = ExcelDocument.Create(new MemoryStream())) {
            OfficeIMO.Tests.ExcelPackageWriterFixtures.WithoutOptionalTheme(document);
            var sheet = document.AddSheet("Text");
            sheet.Cell(1, 1).Value(value);
            sheet.Cell(1, 2).Value("inline");
            sheet.Cell(1, 3).Value("plain");
            var cells = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData()).ToDictionary(cell => cell.Reference!);
            cells["B1"].ValueText = null;
            cells["B1"].ValueType = ExcelCellValueType.InlineString;
            var inline = cells["B1"].GetOrCreateInlineString();
            inline.Append(inline.CreateElement(inline.NamespaceId, "t")).SetInnerText(value);
            cells["C1"].ValueType = ExcelCellValueType.String;
            cells["C1"].ValueText = value;
            sheet.MarkRequiresSavePreparation();
            document.Save(stream, new ExcelSaveOptions { FastPackageWriter = !standardWriter });
            Assert.Equal(standardWriter ? ExcelSavePackageWriter.StandardPackage : ExcelSavePackageWriter.SimplePackage,
                document.LastSaveDiagnostics.Writer);
        }
        stream.Position = 0;
        using (var package = SpreadsheetDocument.Open(stream, false)) {
            var writtenCells = package.WorkbookPart!.WorksheetParts.Single().Worksheet.Descendants<Cell>()
                .ToDictionary(cell => cell.CellReference!.Value!);
            var cell = writtenCells["A1"];
            int index = int.Parse(cell.CellValue!.Text, CultureInfo.InvariantCulture);
            Assert.Equal(value, package.WorkbookPart.SharedStringTablePart!.SharedStringTable!
                .Elements<SharedStringItem>().ElementAt(index).InnerText);
            Assert.Equal(value, writtenCells["B1"].InlineString!.InnerText);
            Assert.Equal(value, writtenCells["C1"].CellValue!.Text);
        }

        stream.Position = 0;
        using var reopened = ExcelDocument.Load(stream);
        for (int column = 1; column <= 3; column++) {
            Assert.True(reopened["Text"].TryGetCellText(1, column, out string actual));
            Assert.Equal(value, actual);
        }
    }

    [Fact]
    public void ExtendedPackagePreservesCarriageReturnsInSharedStrings() {
        const string value = "First\r\nSecond\rThird";
        using var stream = new MemoryStream();
        using (var document = ExcelDocument.Create(new MemoryStream())) {
            var sheet = document.AddSheet("Text");
            sheet.Cell(1, 1).Value(value);
            sheet.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "One" }, new[] { new OfficeSeries("Values", new[] { 1.0 }) }), new OfficeIMO.Excel.ExcelChartOptions { Row = 2, Column = 3, Title = "Values" });
            document.Save(stream);
            Assert.Equal(ExcelSavePackageWriter.ExtendedPackage, document.LastSaveDiagnostics.Writer);
        }

        stream.Position = 0;
        using var reopened = ExcelDocument.Load(stream);
        Assert.True(reopened["Text"].TryGetCellText(1, 1, out string actual));
        Assert.Equal(value, actual);
    }

    [Fact]
    public void ExtendedPackageFallbackPreservesCarriageReturnsInWorksheetCells() {
        const string value = "First\r\nSecond\rThird\nFourth";
        using var stream = new MemoryStream();
        using (var document = ExcelDocument.Create(new MemoryStream())) {
            var sheet = document.AddSheet("Text");
            sheet.Cell(1, 1).Value(value);
            sheet.Cell(1, 2).Value("inline");
            sheet.Cell(1, 3).Value("plain");
            sheet.Cell(1, 4).Value("#DIV/0!");
            var cells = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData())
                .ToDictionary(cell => cell.Reference!);
            cells["B1"].ValueText = null;
            cells["B1"].ValueType = ExcelCellValueType.InlineString;
            var inline = cells["B1"].GetOrCreateInlineString();
            inline.Append(inline.CreateElement(OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.SpreadsheetML, "t")).SetInnerText(value);
            cells["C1"].ValueType = ExcelCellValueType.String;
            cells["C1"].ValueText = value;
            cells["D1"].ValueType = ExcelCellValueType.Error;
            sheet.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "One" }, new[] { new OfficeSeries("Values", new[] { 1.0 }) }), new OfficeIMO.Excel.ExcelChartOptions { Row = 2, Column = 3, Title = "Values" });
            sheet.MarkRequiresSavePreparation();
            document.Save(stream);
            Assert.Equal(ExcelSavePackageWriter.ExtendedPackage, document.LastSaveDiagnostics.Writer);
        }

        stream.Position = 0;
        using var package = SpreadsheetDocument.Open(stream, false);
        var textSheetId = package.WorkbookPart!.Workbook.Sheets!.Elements<Sheet>()
            .Single(sheet => sheet.Name!.Value == "Text").Id!.Value!;
        var worksheetPart = (WorksheetPart)package.WorkbookPart.GetPartById(textSheetId);
        var writtenCells = worksheetPart.Worksheet.Descendants<Cell>()
            .ToDictionary(cell => cell.CellReference!.Value!);
        Assert.Equal(value, writtenCells["B1"].InlineString!.InnerText);
        Assert.Equal(value, writtenCells["C1"].CellValue!.Text);
        Assert.Equal(CellValues.Error, writtenCells["D1"].DataType!.Value);

        stream.Position = 0;
        using var reopened = ExcelDocument.Load(stream);
        foreach (int column in new[] { 1, 2, 3 }) {
            Assert.True(reopened["Text"].TryGetCellText(1, column, out string actual));
            Assert.Equal(value, actual);
        }
    }

    [Fact]
    public void StandardPackagePreservesCarriageReturnsAcrossMultipleWorksheets() {
        using var stream = new MemoryStream();
        using (var document = ExcelDocument.Create(new MemoryStream())) {
            for (int index = 0; index < 12; index++) {
                var sheet = document.AddSheet("Text" + index);
                sheet.Cell(1, 1).Value("Sheet" + index + "\r\nLine\rEnd");
                var cell = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData()).Single();
                cell.ValueText = null;
                cell.ValueType = ExcelCellValueType.InlineString;
                var inline = cell.GetOrCreateInlineString();
                inline.Append(inline.CreateElement(OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.SpreadsheetML, "t"))
                    .SetInnerText("Sheet" + index + "\r\nLine\rEnd");
                sheet.MarkRequiresSavePreparation();
            }
            document.Save(stream, new ExcelSaveOptions { FastPackageWriter = false });
            Assert.Equal(ExcelSavePackageWriter.StandardPackage, document.LastSaveDiagnostics.Writer);
        }

        stream.Position = 0;
        using (var package = SpreadsheetDocument.Open(stream, false)) {
            foreach (var sheet in package.WorkbookPart!.Workbook.Sheets!.Elements<Sheet>()) {
                int index = int.Parse(sheet.Name!.Value!.Substring(4), CultureInfo.InvariantCulture);
                var part = (WorksheetPart)package.WorkbookPart.GetPartById(sheet.Id!.Value!);
                var cell = part.Worksheet.Descendants<Cell>().Single();
                string actual = cell.InlineString!.InnerText;
                Assert.Equal("Sheet" + index + "\r\nLine\rEnd", actual);
            }
        }

        stream.Position = 0;
        using var reopened = ExcelDocument.Load(stream);
        for (int index = 0; index < 12; index++) {
            Assert.True(reopened["Text" + index].TryGetCellText(1, 1, out string actual));
            Assert.Equal("Sheet" + index + "\r\nLine\rEnd", actual);
        }
    }

    [Fact]
    public void CarriageReturnScanDoesNotMaterializeUntouchedWorksheets() {
        using var source = new MemoryStream();
        using (var created = ExcelDocument.Create(new MemoryStream())) {
            created.AddSheet("Changed").Cell(1, 1).Value("before");
            created.AddSheet("Untouched").Cell(1, 1).Value("raw");
            created.Save(source, new ExcelSaveOptions { FastPackageWriter = false });
        }

        source.Position = 0;
        using var document = ExcelDocument.Load(source);
        const int ns = OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.SpreadsheetML;
        string? untouchedId = null;
        foreach (var sheet in document.WorkbookRoot.Child(ns, "sheets").Children(ns, "sheet")) {
            if (sheet.Attribute("name") == "Untouched") untouchedId = sheet.Attribute(OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.Relationships, "id");
        }
        Assert.NotNull(untouchedId);
        ExcelPartRef untouchedPart = document.WorkbookPartRoot.GetPartById(untouchedId);
        Assert.False(untouchedPart.IsRootLoaded);

        var changed = document["Changed"];
        changed.Cell(1, 1).Value("after\rvalue");
        ExcelGridCell changedCell = ExcelWorksheetScan.Cells(changed.GetOrCreateSheetData()).Single();
        changedCell.ValueText = null;
        changedCell.ValueType = ExcelCellValueType.InlineString;
        var inline = changedCell.GetOrCreateInlineString();
        inline.Append(inline.CreateElement(OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.SpreadsheetML, "t")).SetInnerText("after\rvalue");
        changed.MarkRequiresSavePreparation();
        Assert.True(ExcelSheet.TryGetLoadedGrid(changed.WorksheetPart, out _));
        Assert.False(ExcelSheet.TryGetLoadedGrid(untouchedPart, out _));
        Assert.False(untouchedPart.IsRootLoaded);
    }

    [Fact]
    public void SafePreflightPreservesCarriageReturnsWhenRepairingSharedStringCounts() {
        const string value = "First\r\nSecond\rThird";
        using var source = new MemoryStream();
        using (var created = ExcelDocument.Create(new MemoryStream())) {
            created.AddSheet("Text").Cell(1, 1).Value(value);
            created.Save(source, new ExcelSaveOptions { FastPackageWriter = false });
        }

        source.Position = 0;
        using (var package = SpreadsheetDocument.Open(source, true, new OpenSettings { AutoSave = false })) {
            SharedStringTablePart part = package.WorkbookPart!.SharedStringTablePart!;
            SharedStringTable table = part.SharedStringTable!;
            table.Count = 99U;
            table.UniqueCount = 99U;
            using Stream target = part.GetStream(FileMode.Create, FileAccess.Write);
            ExcelXmlPartWriter.WritePreservingLineEndings(target, table.WriteTo);
        }

        source.Position = 0;
        using var document = ExcelDocument.Load(source);
        using var output = new MemoryStream();
        document.Save(output, new ExcelSaveOptions {
            FastPackageWriter = false,
            SafePreflight = true
        });

        output.Position = 0;
        using var written = SpreadsheetDocument.Open(output, false);
        SharedStringTable repaired = written.WorkbookPart!.SharedStringTablePart!.SharedStringTable!;
        Assert.Equal(1U, repaired.Count!.Value);
        Assert.Equal(1U, repaired.UniqueCount!.Value);
        Assert.Equal(value, repaired.Elements<SharedStringItem>().Single().InnerText);
    }

    private static IEnumerable<string> Values() {
        yield return "";
        yield return " \tŁódź 😀 &<> '\"\n ";
        yield return "before\r\nafter\rmiddle\nlast";
        yield return new string(Enumerable.Range(0, 32).Select(value => (char)value).ToArray()) + "valid";
        yield return string.Concat(Enumerable.Repeat("&<>\u0001", 1000));
        foreach (int offset in new[] { 0, 15, 16, 31, 32, 63, 64, 4096, 32000 }) {
            yield return new string('a', offset) + "&<\u0001>tail";
            yield return "<&>" + new string('b', offset);
            yield return new string('c', offset) + "_x0041_ _x00\u000141_ 😀_plain_\u0002&end";
        }
    }
}
