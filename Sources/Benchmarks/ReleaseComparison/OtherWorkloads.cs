using System.Globalization;
#if OFFICEIMO_RELEASE
using OfficeIMO.CSV;
#else
using OfficeIMO.Csv;
#endif
using OfficeIMO.Pdf;
using OfficeIMO.Reader;
using OfficeIMO.Reader.Excel;
using OfficeIMO.Reader.Pdf;
using OfficeIMO.Reader.PowerPoint;
using OfficeIMO.Reader.Word;

namespace OfficeIMO.ReleaseComparison;

/// <summary>PDF generation, text, Markdown and table extraction, and merging.</summary>
internal static class PdfWorkloads {
    internal static byte[] Generate() => Generate(Content.PdfSections);

    internal static byte[] Generate(int sections) {
        PdfDocument document = PdfDocument.Create();
        for (int section = 0; section < sections; section++) {
            document.AddHeading("Section " + section.ToString(CultureInfo.InvariantCulture));
            for (int index = 0; index < 8; index++) document.AddParagraph(Content.Sentence(section * 8 + index));
            var rows = new List<string[]>(Content.ReportTableRows);
            for (int row = 0; row < Content.ReportTableRows; row++) {
                var cells = new string[Content.ReportTableColumns];
                for (int column = 0; column < cells.Length; column++) cells[column] = Content.Cell(section, row, column);
                rows.Add(cells);
            }
            document.AddTable(rows);
        }
        return document.ToBytes();
    }

    internal static string ExtractText() => ExtractText(Fixtures.PdfReport);

    internal static string ExtractText(string path) => PdfDocument.Load(path).ExtractText();

    internal static string ExtractMarkdown() => PdfDocument.Load(Fixtures.PdfReport).ExtractMarkdown();

    /// <summary>Tables found on every page, as rows times columns summed over the document.</summary>
    internal static long ExtractTables() {
        long cells = 0;
        int tables = 0;
        foreach (PdfStructuredTablePage page in PdfDocument.Load(Fixtures.PdfReport).ExtractTablesByPage()) {
            foreach (PdfStructuredTable table in page.Tables) {
                tables++;
                foreach (string[] row in table.Rows) cells += row.Length;
            }
        }
        return cells * 1_000L + tables;
    }

    /// <summary>
    /// Merges copies of the report into one file. 3.6.2 merges a list in one call; 4.0 appends one document at a
    /// time, which is the only multi-document merge its public API offers.
    /// </summary>
    internal static byte[] Merge(int copies) {
#if OFFICEIMO_RELEASE
        var documents = new List<PdfDocument>(copies);
        for (int index = 0; index < copies; index++) documents.Add(PdfDocument.Load(Fixtures.PdfReport));
        return PdfDocument.Merge(documents).ToBytes();
#else
        PdfDocument merged = PdfDocument.Load(Fixtures.PdfReport);
        for (int index = 1; index < copies; index++) merged = merged.Append(PdfDocument.Load(Fixtures.PdfReport));
        return merged.ToBytes();
#endif
    }
}

/// <summary>OfficeIMO.Reader text extraction from each format, through one reader with every handler.</summary>
internal static class ReaderWorkloads {
    private static readonly OfficeDocumentReader Reader = new OfficeDocumentReaderBuilder()
        .AddWordHandler()
        .AddExcelHandler()
        .AddPowerPointHandler()
        .AddPdfHandler()
        .Build();

    internal static int Read(string path) => Reader.ReadDocument(path).GetText().Length;
}

/// <summary>CSV parsing and writing at 100,000 rows.</summary>
internal static class CsvWorkloads {
    internal static long Parse() {
        CsvDocument document = CsvDocument.Load(Fixtures.Csv);
        long characters = 0;
        int rows = 0;
        foreach (CsvRow row in document.AsEnumerable()) {
            rows++;
            for (int column = 0; column < 6; column++) characters += (row[column]?.ToString() ?? string.Empty).Length;
        }
        return characters * 1_000_000L + rows;
    }

    internal static string Write() {
        CsvDocument document = CsvDocument.Create();
#if OFFICEIMO_RELEASE
        document.WithHeader("Id", "Name", "Region", "Amount", "Date", "Active");
#else
        document.Header("Id", "Name", "Region", "Amount", "Date", "Active");
#endif
        for (int row = 0; row < Content.CsvRows; row++) {
            document.AddRow(row, "Customer " + row.ToString(CultureInfo.InvariantCulture),
                (row % 4) switch { 0 => "North", 1 => "South", 2 => "East, Coastal", _ => "West" },
                row * 1.25, new DateTime(2026, row % 12 + 1, 15), row % 2 == 0);
        }
        return document.ToString();
    }
}
