using System.Diagnostics;
using OfficeIMO.Pdf;
using OfficeIMO.Word;

namespace OfficeIMO.ReleaseComparison;

/// <summary>
/// Runs every workload once and prints what its output reads back as, one line per lane. Run it on both builds and
/// diff the output: matching lines mean both versions did the same work. Pass lane-name prefixes to run fewer lanes.
/// </summary>
internal static class Validation {
    internal static int Run(string[] filters) {
        Fixtures.EnsurePrepared();
        string scratch = Path.Combine(Path.GetTempPath(), "officeimo-release-validate-" + Environment.ProcessId);
        Directory.CreateDirectory(scratch);
        try {
            var lanes = new (string Name, Func<string> Observe)[] {
                ("Word.CreateReport", () => Docx(WordWorkloads.CreateReport())),
                ("Word.CreateTables", () => Docx(WordWorkloads.CreateTables())),
                ("Word.CreateImages", () => Docx(WordWorkloads.CreateImages())),
                ("Word.OpenAndReadAll", () => WordWorkloads.ReadAll(Fixtures.WordReport).ToString()),
                ("Word.OpenEditSave", () => Docx(WordWorkloads.OpenEditSave())),
                ("Word.FindAndReplace", () => Docx(WordWorkloads.FindAndReplace()) + Contains(WordWorkloads.FindAndReplace(), Content.ReplaceText)),
                ("Word.FillTemplate", () => Docx(WordWorkloads.FillTemplate()) + Contains(WordWorkloads.FillTemplate(), "Northwind Traders")),
                ("Word.MailMerge", () => Docx(WordWorkloads.MailMerge()) + Contains(WordWorkloads.MailMerge(), "Northwind 19")),
                ("Word.Compare", () => CompareSummary(scratch)),
                ("WordLarge.CreateLarge", () => Docx(WordWorkloads.CreateLarge())),
                ("WordLarge.OpenAndReadAllLarge", () => WordWorkloads.ReadAll(Fixtures.WordLarge).ToString()),
                ("Conversion.WordToPdf", () => PdfText(ConversionWorkloads.WordToPdf())),
                ("Conversion.WordToMarkdown", () => Lines(ConversionWorkloads.WordToMarkdown())),
                ("Conversion.MarkdownToWord", () => Docx(ConversionWorkloads.MarkdownToWord())),
                ("Conversion.WordToHtml", () => Tags(ConversionWorkloads.WordToHtml())),
                ("Conversion.HtmlToWord", () => Docx(ConversionWorkloads.HtmlToWord())),
                ("Conversion.MarkdownToHtml", () => Tags(ConversionWorkloads.MarkdownToHtml())),
                ("Excel.Write100k", () => ExcelWorkloads.ReadBack(ExcelWorkloads.Write100k()).ToString()),
                ("Excel.OpenAndReadAll100k", () => ExcelWorkloads.ReadAll().ToString()),
                ("Excel.OpenEditSave100k", () => ExcelWorkloads.ReadBack(ExcelWorkloads.OpenEditSave()).ToString()),
                ("PowerPoint.CreateDeck", () => Pptx(PowerPointWorkloads.CreateDeck(Content.DeckSlides), scratch)),
                ("PowerPoint.OpenAndReadAll", () => PowerPointWorkloads.ReadAll(Fixtures.PowerPointDeck).ToString()),
                ("PowerPoint.OpenEditSave", () => Pptx(PowerPointWorkloads.OpenEditSave(), scratch)),
                ("PowerPoint.ReplaceText", () => Pptx(PowerPointWorkloads.ReplaceText(), scratch)),
                ("PowerPointLarge.CreateLargeDeck", () => Pptx(PowerPointWorkloads.CreateDeck(Content.LargeDeckSlides), scratch)),
                ("PowerPointLarge.OpenAndReadAllLarge", () => PowerPointWorkloads.ReadAll(Fixtures.PowerPointLarge).ToString()),
                ("Pdf.Generate", () => PdfText(PdfWorkloads.Generate())),
                ("Pdf.ExtractText", () => Words(PdfWorkloads.ExtractText())),
                ("Reader.ReadWord", () => ReaderWorkloads.Read(Fixtures.WordReport).ToString()),
                ("Reader.ReadExcel", () => ReaderWorkloads.Read(Fixtures.Excel10k).ToString()),
                ("Reader.ReadPowerPoint", () => ReaderWorkloads.Read(Fixtures.PowerPointDeck).ToString()),
                ("Reader.ReadPdf", () => ReaderWorkloads.Read(Fixtures.PdfReport).ToString()),
                ("Csv.Parse100k", () => CsvWorkloads.Parse().ToString()),
                ("Csv.Write100k", () => Lines(CsvWorkloads.Write())),
            };

            int failures = 0;
            foreach ((string name, Func<string> observe) in lanes) {
                if (filters.Length > 0 && !filters.Any(filter => name.StartsWith(filter, StringComparison.OrdinalIgnoreCase))) continue;
                var watch = Stopwatch.StartNew();
                string result;
                try {
                    result = observe();
                } catch (Exception exception) {
                    failures++;
                    result = "FAILED " + exception.GetType().Name + ": " + exception.Message.Split('\n')[0];
                }
                Console.WriteLine(name + "\t" + result);
                Console.Error.WriteLine(name + " " + watch.ElapsedMilliseconds + " ms");
            }
            return failures == 0 ? 0 : 1;
        } finally {
            Directory.Delete(scratch, recursive: true);
        }
    }

    private static string Docx(byte[] bytes) {
        using WordDocument document = WordDocument.Load(new MemoryStream(bytes, writable: false));
        return "paragraphs=" + document.Paragraphs.Count + " tables=" + document.Tables.Count + " images=" + document.Images.Count +
               " observation=" + WordWorkloads.Observe(document);
    }

    private static string Contains(byte[] bytes, string text) {
        using WordDocument document = WordDocument.Load(new MemoryStream(bytes, writable: false));
        int count = document.Paragraphs.Count(paragraph => paragraph.Text.Contains(text, StringComparison.Ordinal));
        return " containing[" + text + "]=" + count;
    }

    /// <summary>Counts tracked insertions and deletions in the main part, independent of either version's object model.</summary>
    private static string CompareSummary(string scratch) {
        string output = Path.Combine(scratch, "compare.docx");
        WordWorkloads.Compare(output);
        using var archive = System.IO.Compression.ZipFile.OpenRead(output);
        using var reader = new StreamReader(archive.GetEntry("word/document.xml")!.Open());
        string xml = reader.ReadToEnd();
        return "insertions=" + CountOf(xml, "<w:ins ") + " deletions=" + CountOf(xml, "<w:del ") +
               " revisedText=" + CountOf(xml, "Revised.");
    }

    private static string Pptx(byte[] bytes, string scratch) {
        string path = Path.Combine(scratch, "deck.pptx");
        File.WriteAllBytes(path, bytes);
        return PowerPointWorkloads.ReadAll(path).ToString();
    }

    private static string PdfText(byte[] bytes) => Words(PdfDocument.Load(new MemoryStream(bytes, writable: false)).ExtractText());

    private static string Words(string text) {
        int contoso = CountOf(text, "Contoso");
        int words = text.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).Length;
        return "words=" + words + " contoso=" + contoso;
    }

    private static string Lines(string text) => "lines=" + text.Split('\n').Length + " contoso=" + CountOf(text, "Contoso");

    private static string Tags(string html) =>
        "p=" + CountOf(html, "<p") + " table=" + CountOf(html, "<table") + " li=" + CountOf(html, "<li") + " contoso=" + CountOf(html, "Contoso");

    private static int CountOf(string text, string value) {
        int count = 0;
        for (int index = text.IndexOf(value, StringComparison.Ordinal); index >= 0; index = text.IndexOf(value, index + value.Length, StringComparison.Ordinal)) count++;
        return count;
    }
}
