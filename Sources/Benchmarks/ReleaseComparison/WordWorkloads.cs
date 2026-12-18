using System.Globalization;
using OfficeIMO.Word;

namespace OfficeIMO.ReleaseComparison;

/// <summary>Word workloads written against the public API both versions share; adapters cover the differences.</summary>
internal static class WordWorkloads {
    internal static byte[] CreateReport(bool edited = false) {
        using WordDocument document = WordDocument.Create();
        AddReportBody(document, edited);
        return document.ToBytes();
    }

    private static void AddReportBody(WordDocument document, bool edited) {
        int table = 0;
        for (int index = 0; index < Content.ReportParagraphs; index++) {
            if (index % 20 == 0) {
                WordParagraph heading = document.AddParagraph("Section " + (index / 20).ToString(CultureInfo.InvariantCulture));
                SetHeading(heading);
            }

            string text = edited && index % 10 == 3 ? Content.Sentence(index) + " Revised." : Content.Sentence(index);
            WordParagraph paragraph = document.AddParagraph(text);
            if (index % 3 == 0) paragraph.Bold = true;
            if (index % 5 == 0) paragraph.Italic = true;
            if (index % 7 == 0) paragraph.FontSize = OfficeLength.Points(14);

            if (index % 20 == 10 && table < Content.ReportTables) {
                AddTable(document, table++, Content.ReportTableRows, Content.ReportTableColumns);
            }
            if (index % 40 == 20) {
                using var image = new MemoryStream(Content.Image, writable: false);
                AddImage(document.AddParagraph(), image, "logo.png");
            }
        }
    }

    private static WordTable AddTable(WordDocument document, int index, int rows, int columns) {
        WordTable table = document.AddTable(rows, columns);
        for (int row = 0; row < rows; row++) {
            for (int column = 0; column < columns; column++) {
                table.Rows[row].Cells[column].Paragraphs[0].Text = Content.Cell(index, row, column);
            }
        }
        return table;
    }

    internal static byte[] CreateLarge() {
        using WordDocument document = WordDocument.Create();
        int tableEvery = Content.LargeParagraphs / Content.LargeTables;
        for (int index = 0; index < Content.LargeParagraphs; index++) {
            if (index % 250 == 0) {
                SetHeading(document.AddParagraph("Chapter " + (index / 250).ToString(CultureInfo.InvariantCulture)));
            }
            WordParagraph paragraph = document.AddParagraph(Content.Sentence(index));
            if (index % 4 == 0) paragraph.Bold = true;
            if (index % tableEvery == tableEvery / 2) AddTable(document, index / tableEvery, Content.ReportTableRows, Content.ReportTableColumns);
        }
        return document.ToBytes();
    }

    /// <summary>Tables built from objects: 10 tables of 200 records with six typed properties each.</summary>
    internal static byte[] CreateObjectTables() {
        var records = new List<object>(Content.ObjectTableRows);
        for (int index = 0; index < Content.ObjectTableRows; index++) {
            records.Add(new SalesRecord(index, "Customer " + index.ToString(CultureInfo.InvariantCulture),
                (index % 4) switch { 0 => "North", 1 => "South", 2 => "East", _ => "West" },
                index * 1.25, new DateTime(2026, 1, 1).AddDays(index), index % 2 == 0));
        }
        using WordDocument document = WordDocument.Create();
        for (int table = 0; table < Content.ObjectTables; table++) {
            document.AddParagraph("Contoso table " + table.ToString(CultureInfo.InvariantCulture));
            document.AddTable(records);
        }
        return document.ToBytes();
    }

    public sealed record SalesRecord(int Id, string Name, string Region, double Amount, DateTime Date, bool Active);

    internal static byte[] CreateTables() {
        using WordDocument document = WordDocument.Create();
        for (int index = 0; index < Content.TablesLaneTables; index++) {
            document.AddParagraph("Table " + index.ToString(CultureInfo.InvariantCulture));
            AddTable(document, index, Content.TablesLaneRows, Content.TablesLaneColumns);
        }
        return document.ToBytes();
    }

    internal static byte[] CreateImages() {
        using WordDocument document = WordDocument.Create();
        for (int index = 0; index < Content.ImagesLaneImages; index++) {
            document.AddParagraph("Figure " + index.ToString(CultureInfo.InvariantCulture));
            using var image = new MemoryStream(Content.Image, writable: false);
            AddImage(document.AddParagraph(), image, "logo" + index.ToString(CultureInfo.InvariantCulture) + ".png");
        }
        return document.ToBytes();
    }

    /// <summary>Every paragraph, table cell, header and footer, plus the image count.</summary>
    internal static long ReadAll(string path) {
        using WordDocument document = WordDocument.Load(path);
        return Observe(document);
    }

    internal static long Observe(WordDocument document) {
        long characters = 0;
        int paragraphs = 0;
        foreach (WordParagraph paragraph in document.Paragraphs) {
            characters += paragraph.Text.Length;
            paragraphs++;
        }
        int cells = 0;
        foreach (WordTable table in document.Tables) {
            foreach (WordTableRow row in table.Rows) {
                foreach (WordTableCell cell in row.Cells) {
                    cells++;
                    foreach (WordParagraph paragraph in cell.Paragraphs) characters += paragraph.Text.Length;
                }
            }
        }
        return characters * 1_000_000L + paragraphs * 100L + cells % 100 + document.Images.Count * 10_000_000_000_000L;
    }

    internal static byte[] OpenEditSave() {
        using WordDocument document = WordDocument.Load(Fixtures.WordReport);
        document.AddParagraph("Appended after review.").Bold = true;
        document.Tables[0].Rows[1].Cells[1].Paragraphs[0].Text = "Edited";
        document.Paragraphs[5].Italic = true;
        return document.ToBytes();
    }

    internal static byte[] FindAndReplace() {
        using WordDocument document = WordDocument.Load(Fixtures.WordReport);
        int replaced = document.ReplaceAll(Content.FindText, Content.ReplaceText, new OfficeTextSearchOptions { MatchCase = true });
        if (replaced != Content.ReportParagraphs) throw new InvalidOperationException("Replaced " + replaced + " occurrences.");
        return document.ToBytes();
    }

    internal static byte[] CreateMailMergeTemplate() {
        using WordDocument document = WordDocument.Create();
        for (int block = 0; block < Content.MailMergeBlocks; block++) {
            string n = block.ToString(CultureInfo.InvariantCulture);
            document.AddParagraph("Customer: ").AddField(WordFieldType.MergeField, parameters: new List<string> { "Name" + n });
            document.AddParagraph("City: ").AddField(WordFieldType.MergeField, parameters: new List<string> { "City" + n });
            document.AddParagraph(Content.Sentence(block));
        }
        return document.ToBytes();
    }

    private static readonly Dictionary<string, string> MergeValues = Enumerable.Range(0, Content.MailMergeBlocks)
        .SelectMany(block => new[] {
            new KeyValuePair<string, string>("Name" + block.ToString(CultureInfo.InvariantCulture), "Northwind " + block.ToString(CultureInfo.InvariantCulture)),
            new KeyValuePair<string, string>("City" + block.ToString(CultureInfo.InvariantCulture), "Warsaw")
        })
        .ToDictionary(pair => pair.Key, pair => pair.Value);

    internal static byte[] MailMerge() {
        using WordDocument document = WordDocument.Load(Fixtures.WordMailMerge);
        WordMailMerge.Execute(document, MergeValues);
        return document.ToBytes();
    }

    internal static byte[] CreateFillTemplate() {
        using WordDocument document = WordDocument.Create();
        SetHeading(document.AddParagraph("Invoice {{Number}} for {{Customer}}"));
        document.AddParagraph("Issued {{Date}} by {{Seller}}. Payment is due within {{Terms}} days.");
        WordTable table = document.AddTable(2, 4);
        string[] header = { "Item", "Quantity", "Price", "Total" };
        for (int column = 0; column < 4; column++) table.Rows[0].Cells[column].Paragraphs[0].Text = header[column];
        document.AddParagraph("Thank you, {{Customer}}.");
        return document.ToBytes();
    }

    /// <summary>Fills placeholders and grows the line-item table, like an invoice template.</summary>
    internal static byte[] FillTemplate() {
        using WordDocument document = WordDocument.Load(Fixtures.WordTemplate);
        document.ReplaceAll("{{Number}}", "INV-2026-001");
        document.ReplaceAll("{{Customer}}", "Northwind Traders");
        document.ReplaceAll("{{Date}}", "2026-12-09");
        document.ReplaceAll("{{Seller}}", "Contoso");
        document.ReplaceAll("{{Terms}}", "30");
        WordTable table = document.Tables[0];
        for (int row = 0; row < Content.TemplateRows; row++) {
            WordTableRow added = row == 0 ? table.Rows[1] : table.AddRow();
            string n = row.ToString(CultureInfo.InvariantCulture);
            added.Cells[0].Paragraphs[0].Text = "Item " + n;
            added.Cells[1].Paragraphs[0].Text = (row % 5 + 1).ToString(CultureInfo.InvariantCulture);
            added.Cells[2].Paragraphs[0].Text = "10.00";
            added.Cells[3].Paragraphs[0].Text = ((row % 5 + 1) * 10).ToString(CultureInfo.InvariantCulture) + ".00";
        }
        return document.ToBytes();
    }

    // 3.6.2 names paragraph styles WordParagraphStyles and takes the image file name as an argument; 4.0 uses
    // WordParagraphStyle and WordImageOptions.
#if OFFICEIMO_RELEASE
    private static void SetHeading(WordParagraph paragraph) => paragraph.Style = WordParagraphStyles.Heading1;

    private static void AddImage(WordParagraph paragraph, Stream image, string fileName) =>
        paragraph.AddImage(image, fileName, OfficeLength.Pixels(120), OfficeLength.Pixels(60));
#else
    private static void SetHeading(WordParagraph paragraph) => paragraph.Style = WordParagraphStyle.Heading1;

    private static void AddImage(WordParagraph paragraph, Stream image, string fileName) =>
        paragraph.AddImage(image, OfficeLength.Pixels(120), OfficeLength.Pixels(60), new WordImageOptions { FileName = fileName });
#endif

    /// <summary>Writes a tracked-changes document of the differences between the report and its revision.</summary>
    internal static long Compare(string outputPath) {
#if OFFICEIMO_RELEASE
        using (WordDocument result = WordDocumentComparer.Compare(Fixtures.WordReport, Fixtures.WordReportEdited)) {
            result.Save(outputPath);
        }
#else
        WordDocumentComparer.Compare(Fixtures.WordReport, Fixtures.WordReportEdited, outputPath);
#endif
        return new FileInfo(outputPath).Length;
    }
}
