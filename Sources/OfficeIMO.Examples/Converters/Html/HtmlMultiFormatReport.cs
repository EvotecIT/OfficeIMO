using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Html;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;

namespace OfficeIMO.Examples.Html;

internal static partial class Html {
    /// <summary>Exports one prepared HTML report to PDF, editable Word, and typed Excel.</summary>
    public static void Example_HtmlMultiFormatReport(string folderPath, string? sourcePath = null) {
        sourcePath = Path.GetFullPath(sourcePath ?? Path.Combine(AppContext.BaseDirectory, "Converters", "Html", "Content", "Reports", "service-review.html"));
        string name = Path.GetFileNameWithoutExtension(sourcePath);
        string outputFolder = Path.Combine(folderPath, "MultiFormatReport", name);
        Directory.CreateDirectory(outputFolder);
        string stem = Path.Combine(outputFolder, name);

        // Parsing, resource policy, and semantic analysis are shared by the format adapters.
        HtmlConversionDocument report = HtmlConversionDocument.Load(sourcePath);
        File.WriteAllText(stem + ".html", report.ExportSourceHtml());

        var pdfOptions = new HtmlPdfExportOptions {
            Mode = HtmlRenderMode.Paged,
            PageSize = OfficePageSizes.A4,
            Margins = HtmlRenderMargins.All(36D),
            BackgroundColor = OfficeColor.White
        };
        var pdf = report.SaveAsPdf(stem + ".pdf", pdfOptions);

        OfficeConversionReport wordReport = null!;
        using WordDocument word = report.ToWord(new HtmlWordExportOptions {
            DefaultPageSize = WordPaperSize.A4,
            SectionTagHandling = WordHtmlSectionTagHandling.Block,
            OnReport = r => wordReport = r
        });

        word.PageSetup.Margins.Type = WordMargin.Narrow;
        word.Save(stem + ".docx");

        OfficeConversionReport excelReport = null!;
        using ExcelDocument excel = report.ToExcel(new HtmlExcelExportOptions {
            Mode = HtmlImportMode.Generic,
            ImportTypedCellValues = true,
            OnReport = r => excelReport = r
        });
        foreach (ExcelSheet sheet in excel.Sheets) {
            sheet.AutoFitColumns();
            var (firstRow, firstColumn, lastRow, lastColumn) = ExcelA1.ParseRange(sheet.UsedRange.Address);
            if (firstColumn == lastColumn) {
                sheet.Range(firstRow, firstColumn, lastRow, firstColumn).WrapText(); sheet.ColumnWidth(firstColumn, ExcelColumnWidth.Characters(80D));
                for (int row = firstRow; row <= lastRow; row++) sheet.Cell(row, firstColumn).VerticalAlignment(ExcelVerticalAlignment.Top);
            }
            sheet.AutoFitRows();
            sheet.PageSetup.FitToWidth = 1; sheet.PageSetup.FitToHeight = 0; sheet.PageSetup.PaperSize = ExcelPaperSize.A4;
            sheet.PageSetup.Margins(ExcelMarginPreset.Narrow);
        }
        excel.Save(stem + ".xlsx");

        var index = new List<string> { "# " + name, "", "Exported from `" + Path.GetFileName(sourcePath) + "`.", "" };
        var conversionNotes = new SortedSet<string>(StringComparer.Ordinal);
        foreach (var warning in pdf.Diagnostics) conversionNotes.Add("PDF: " + warning.Code + ": " + warning.Message);
        foreach (OfficeDiagnostic diagnostic in wordReport.Diagnostics)
            conversionNotes.Add(diagnostic.Format + ": " + diagnostic.Code + ": " + diagnostic.Message);
        foreach (OfficeDiagnostic diagnostic in excelReport.Diagnostics)
            conversionNotes.Add(diagnostic.Format + ": " + diagnostic.Code + ": " + diagnostic.Message);
        foreach (string extension in new[] { ".html", ".pdf", ".docx", ".xlsx" })
            index.Add("- [" + extension.TrimStart('.').ToUpperInvariant() + "](" + Uri.EscapeDataString(name + extension) + ")");

        // Label each artifact's page images separately, with every page retained.
        void Previews(string label, string route, Action<Action<OfficeImageExportResult>> export) {
            index.Add(""); index.Add("## " + label); index.Add("");
            int page = 0;
            export(image => {
                string fileName = route + "-" + (++page).ToString("D3") + ".png";
                File.WriteAllBytes(Path.Combine(outputFolder, fileName), image.Bytes);
                index.Add("- [Page or sheet " + page + "](" + fileName + ")");
                foreach (var diagnostic in image.Diagnostics)
                    conversionNotes.Add(label + ": " + diagnostic.Code + ": " + diagnostic.Message);
            });
        }
        Previews("Saved PDF pages", "pdf", consume => {
            using var pdfDocument = PdfDocument.Load(stem + ".pdf");
            OfficeConversionReport imageReport = null!;
            var pages = pdfDocument.ToImages(new() { OnReport = r => imageReport = r });
            foreach (var diagnostic in imageReport.Diagnostics)
                conversionNotes.Add("Saved PDF pages: " + diagnostic.Code + ": " + diagnostic.Message);
            foreach (var image in pages) {
                byte[] bytes = image.Bytes;
                if (!OfficeImageReader.TryValidateContent(bytes, ".png", out OfficeImageInfo info))
                    throw new InvalidDataException("The saved PDF preview is not a valid PNG.");
                consume(new OfficeImageExportResult(OfficeImageExportFormat.Png, info.Width, info.Height, bytes));
            }
        });
        Previews("HTML layout pages", "html", consume => {
            var imageOptions = pdfOptions.Clone();
            imageOptions.Format = OfficeImageExportFormat.Png;
            foreach (var image in report.ToImages(imageOptions)) consume(image);
        });
        Previews("Word layout pages", "word", consume => {
            foreach (var image in word.ToImages(new WordImageExportOptions { Format = OfficeImageExportFormat.Png })) consume(image);
        });
        Previews("Excel worksheet layouts", "excel", consume => {
            foreach (var image in excel.ToImages(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Png })) consume(image);
        });
        index.Add(""); index.Add("## Conversion notes"); index.Add("");
        index.Add("Word page images use the same layout as Word PDF export. Excel images use worksheet layouts; page counts can differ from the source report.");
        index.Add("");
        foreach (string note in conversionNotes) index.Add("- " + note);
        if (conversionNotes.Count == 0) index.Add("No conversion or preview diagnostics were reported.");
        File.WriteAllLines(Path.Combine(outputFolder, "index.md"), index);

        Console.WriteLine($"Report outputs: {outputFolder}");
        Console.WriteLine($"PDF pages: {pdf.ItemsWritten}; Excel sheets: {excel.Sheets.Count}");
        foreach (OfficeDiagnostic diagnostic in excelReport.Diagnostics) {
            Console.WriteLine($"{diagnostic.Format}: {diagnostic.Code}: {diagnostic.Message} [{diagnostic.Location}]");
        }
    }
}
