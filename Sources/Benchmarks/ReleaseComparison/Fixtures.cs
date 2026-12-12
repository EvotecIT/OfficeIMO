using System.Globalization;
using System.Text;

namespace OfficeIMO.ReleaseComparison;

/// <summary>
/// Input files every lane reads. They are written once, by whichever side runs <c>prepare</c>, and read by both, so
/// the two versions open byte-identical files. Set <c>OFFICEIMO_RELEASE_FIXTURES</c> to share them between builds.
/// </summary>
internal static class Fixtures {
    internal static string Directory { get; } = Environment.GetEnvironmentVariable("OFFICEIMO_RELEASE_FIXTURES")
        ?? Path.Combine(Path.GetTempPath(), "officeimo-release-fixtures");

    internal static string WordReport => Path.Combine(Directory, "word-report.docx");
    internal static string WordReportEdited => Path.Combine(Directory, "word-report-edited.docx");
    internal static string WordLarge => Path.Combine(Directory, "word-large.docx");
    internal static string WordMailMerge => Path.Combine(Directory, "word-mailmerge.docx");
    internal static string WordTemplate => Path.Combine(Directory, "word-template.docx");
    internal static string Excel100k => Path.Combine(Directory, "excel-100k.xlsx");
    /// <summary>Smaller workbook for the Reader lane: the Reader's default document limits refuse 100,000 rows in both versions.</summary>
    internal static string Excel10k => Path.Combine(Directory, "excel-10k.xlsx");
    internal static string PowerPointDeck => Path.Combine(Directory, "ppt-deck.pptx");
    internal static string PowerPointLarge => Path.Combine(Directory, "ppt-large.pptx");
    internal static string PdfReport => Path.Combine(Directory, "pdf-report.pdf");
    internal static string PdfLarge => Path.Combine(Directory, "pdf-large.pdf");
    internal static string Markdown => Path.Combine(Directory, "report.md");
    internal static string Html => Path.Combine(Directory, "report.html");
    internal static string Csv => Path.Combine(Directory, "rows-100k.csv");

    private static string[] All => new[] {
        WordReport, WordReportEdited, WordLarge, WordMailMerge, WordTemplate, Excel100k, Excel10k, PowerPointDeck,
        PowerPointLarge, PdfReport, PdfLarge, Markdown, Html, Csv
    };

    internal static void EnsurePrepared() {
        string? missing = All.FirstOrDefault(path => !File.Exists(path));
        if (missing != null) {
            throw new InvalidOperationException("Missing fixture " + missing + ". Run 'prepare' with the current build first.");
        }
    }

    internal static void Prepare() {
        System.IO.Directory.CreateDirectory(Directory);
        File.WriteAllBytes(WordReport, WordWorkloads.CreateReport(edited: false));
        File.WriteAllBytes(WordReportEdited, WordWorkloads.CreateReport(edited: true));
        File.WriteAllBytes(WordLarge, WordWorkloads.CreateLarge());
        File.WriteAllBytes(WordMailMerge, WordWorkloads.CreateMailMergeTemplate());
        File.WriteAllBytes(WordTemplate, WordWorkloads.CreateFillTemplate());
        File.WriteAllBytes(Excel100k, ExcelWorkloads.Write(Content.ExcelRows));
        File.WriteAllBytes(Excel10k, ExcelWorkloads.Write(Content.ReaderExcelRows));
        File.WriteAllBytes(PowerPointDeck, PowerPointWorkloads.CreateDeck(Content.DeckSlides));
        File.WriteAllBytes(PowerPointLarge, PowerPointWorkloads.CreateDeck(Content.LargeDeckSlides));
        File.WriteAllBytes(PdfReport, PdfWorkloads.Generate());
        File.WriteAllBytes(PdfLarge, PdfWorkloads.Generate(Content.LargePdfSections));
        File.WriteAllText(Markdown, Content.BuildMarkdown(), new UTF8Encoding(false));
        File.WriteAllText(Html, Content.BuildHtml(), new UTF8Encoding(false));
        File.WriteAllText(Csv, Content.BuildCsv(), new UTF8Encoding(false));
    }
}

/// <summary>Deterministic text shared by every workload, so both sides write and read the same content.</summary>
internal static class Content {
    internal const int ReportParagraphs = 200;
    internal const int ReportTables = 10;
    internal const int ReportTableRows = 10;
    internal const int ReportTableColumns = 5;
    internal const int ReportImages = 5;
    /// <summary>About 1,000 pages of body text at the default page setup.</summary>
    internal const int LargeParagraphs = 25_000;
    internal const int LargeTables = 100;
    internal const int TablesLaneTables = 100;
    internal const int ObjectTables = 10;
    internal const int ObjectTableRows = 200;
    internal const int TablesLaneRows = 20;
    internal const int TablesLaneColumns = 6;
    internal const int ImagesLaneImages = 50;
    internal const int MailMergeBlocks = 20;
    internal const int TemplateRows = 50;
    internal const int ExcelRows = 100_000;
    internal const int ReaderExcelRows = 10_000;
    internal const int ExcelColumns = 8;
    internal const int DeckSlides = 50;
    internal const int LargeDeckSlides = 500;
    internal const int PdfSections = 50;
    internal const int LargePdfSections = 500;
    internal const int MergeCopies = 5;
    internal const int MarkdownSections = 200;
    internal const int CsvRows = 100_000;
    internal const string FindText = "Contoso";
    internal const string ReplaceText = "Fabrikam";

    private static byte[]? _image;

    internal static byte[] Image => _image ??= File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Assets", "logo.png"));

    internal static string Sentence(int index) =>
        "Paragraph " + index.ToString(CultureInfo.InvariantCulture) +
        " reports that Contoso revenue grew in the northern region while costs stayed flat across the quarter.";

    internal static string Cell(int table, int row, int column) =>
        row == 0
            ? "Column " + column.ToString(CultureInfo.InvariantCulture)
            : "T" + table.ToString(CultureInfo.InvariantCulture) + " R" + row.ToString(CultureInfo.InvariantCulture) +
              " C" + column.ToString(CultureInfo.InvariantCulture);

    internal static string BuildMarkdown() {
        var builder = new StringBuilder();
        for (int section = 0; section < MarkdownSections; section++) {
            string n = section.ToString(CultureInfo.InvariantCulture);
            builder.Append("## Section ").Append(n).Append("\n\n");
            builder.Append("Contoso revenue grew **").Append(n).Append("%** in the *northern* region, see [details](https://example.com/").Append(n).Append(").\n\n");
            builder.Append("- First item ").Append(n).Append("\n- Second item with `code`\n- Third item\n\n");
            builder.Append("| Region | Q1 | Q2 |\n|---|---:|---:|\n");
            builder.Append("| North ").Append(n).Append(" | 10 | 20 |\n| South | 30 | 40 |\n\n");
            builder.Append("> A quoted remark for section ").Append(n).Append(".\n\n");
        }
        return builder.ToString();
    }

    internal static string BuildHtml() {
        var builder = new StringBuilder("<!DOCTYPE html><html><head><title>Report</title></head><body>");
        for (int section = 0; section < MarkdownSections; section++) {
            string n = section.ToString(CultureInfo.InvariantCulture);
            builder.Append("<h2>Section ").Append(n).Append("</h2>");
            builder.Append("<p>Contoso revenue grew <b>").Append(n).Append("%</b> in the <i>northern</i> region, see <a href=\"https://example.com/").Append(n).Append("\">details</a>.</p>");
            builder.Append("<ul><li>First item ").Append(n).Append("</li><li>Second item</li><li>Third item</li></ul>");
            builder.Append("<table><tr><th>Region</th><th>Q1</th><th>Q2</th></tr><tr><td>North ").Append(n)
                .Append("</td><td>10</td><td>20</td></tr><tr><td>South</td><td>30</td><td>40</td></tr></table>");
        }
        return builder.Append("</body></html>").ToString();
    }

    internal static string BuildCsv() {
        var builder = new StringBuilder("Id,Name,Region,Amount,Date,Active\n");
        for (int row = 0; row < CsvRows; row++) {
            builder.Append(row.ToString(CultureInfo.InvariantCulture)).Append(",Customer ")
                .Append(row.ToString(CultureInfo.InvariantCulture)).Append(',')
                .Append((row % 4) switch { 0 => "North", 1 => "South", 2 => "\"East, Coastal\"", _ => "West" }).Append(',')
                .Append((row * 1.25).ToString("0.00", CultureInfo.InvariantCulture)).Append(",2026-")
                .Append((row % 12 + 1).ToString("00", CultureInfo.InvariantCulture)).Append("-15,")
                .Append(row % 2 == 0 ? "true" : "false").Append('\n');
        }
        return builder.ToString();
    }
}
