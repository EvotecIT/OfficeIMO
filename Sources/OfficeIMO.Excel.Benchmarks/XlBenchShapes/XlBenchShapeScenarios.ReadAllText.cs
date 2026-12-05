using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using static OfficeIMO.Excel.Benchmarks.XlBenchShapeData;

namespace OfficeIMO.Excel.Benchmarks;

/// <summary>
/// Read-all through each cell's stored text: shared and inline text, and the raw value text of numbers and date
/// serials, as a forward-only DbDataReader GetString lane does. No number or date is parsed or formatted.
/// </summary>
internal static partial class XlBenchShapeScenarios {
    private static long? _expectedReadAllTextChecksum;

    internal static long OfficeImoReadAllText() => OfficeImoReadAllTextCore(null);

    private static long OfficeImoReadAllTextCore(Action<int, int, string>? validate) {
        using var reader = ExcelDocument.OpenReader(new MemoryStream(ReadWorkbook), new ExcelReaderOptions { HasHeaderRow = false });
        long checksum = 0;
        int cells = 0;
        int row = 0;
        while (reader.Read()) {
            row++;
            for (int ordinal = 0; ordinal < reader.FieldCount; ordinal++) {
                string text = reader.GetStoredText(ordinal);
                validate?.Invoke(row, ordinal + 1, text);
                checksum += text.Length;
                cells++;
            }
        }
        return CompleteReadAllText(cells, checksum);
    }

    internal static long OpenXmlReadAllText() => OpenXmlReadAllTextCore(null);

    private static long OpenXmlReadAllTextCore(Action<int, int, string>? validate) {
        using var document = SpreadsheetDocument.Open(new MemoryStream(ReadWorkbook), false);
        var workbookPart = document.WorkbookPart!;
        string[] shared = SharedStrings(workbookPart);
        long checksum = 0;
        int cells = 0;
        using var reader = OpenXmlReader.Create(workbookPart.WorksheetParts.First());
        while (reader.Read()) {
            if (reader.ElementType != typeof(Cell) || !reader.IsStartElement) continue;
            var cell = (Cell)reader.LoadCurrentElement()!;
            string text;
            if (cell.DataType?.Value == CellValues.SharedString) {
                text = shared[int.Parse(cell.CellValue!.InnerText, System.Globalization.CultureInfo.InvariantCulture)];
            } else if (cell.DataType?.Value == CellValues.InlineString) {
                text = cell.InlineString?.InnerText ?? string.Empty;
            } else {
                text = cell.CellValue?.InnerText ?? string.Empty;
            }
            if (validate != null) {
                string reference = cell.CellReference?.Value
                    ?? throw new InvalidDataException("The fixed read-all fixture is missing a cell reference.");
                int column = reference[0] - 'A' + 1;
                int row = int.Parse(reference.AsSpan(1), System.Globalization.CultureInfo.InvariantCulture);
                validate(row, column, text);
            }
            checksum += text.Length;
            cells++;
        }
        return CompleteReadAllText(cells, checksum);
    }

    private static long CompleteReadAllText(int cells, long checksum) {
        if (cells != ReadRows * ReadColumns ||
            (_expectedReadAllTextChecksum is long expected && checksum != expected)) {
            throw new InvalidDataException($"Read-all text returned {cells} cells and checksum {checksum}.");
        }
        return checksum;
    }

    /// <summary>Checks that both lanes return the same text at every position before measurement.</summary>
    internal static void ValidateReadAllText() {
        var expected = new string[ReadRows * ReadColumns];
        long expectedChecksum = OpenXmlReadAllTextCore((row, column, text) => expected[(row - 1) * ReadColumns + column - 1] = text);
        int index = 0;
        long actual = OfficeImoReadAllTextCore((row, column, text) => {
            if (index >= expected.Length || row != index / ReadColumns + 1 || column != index % ReadColumns + 1) {
                throw new InvalidDataException($"Read-all text returned an out-of-order cell at R{row}C{column}.");
            }
            if (!string.Equals(expected[index++], text, StringComparison.Ordinal)) {
                throw new InvalidDataException($"Read-all text R{row}C{column}: expected '{expected[index - 1]}', found '{text}'.");
            }
        });
        if (index != expected.Length || actual != expectedChecksum) {
            throw new InvalidDataException("Read-all text did not return every expected cell.");
        }
        _expectedReadAllTextChecksum = expectedChecksum;
        Console.WriteLine($"VALIDATED_READ_ALL_TEXT cells={expected.Length} checksum={expectedChecksum} oracle=OpenXmlSdk stored-text");
    }
}
