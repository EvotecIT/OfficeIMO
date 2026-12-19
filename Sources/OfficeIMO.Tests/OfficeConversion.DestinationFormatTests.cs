using System.IO.Compression;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using OfficeIMO.Csv;
using OfficeIMO.Data.Conversions;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Html;
using OfficeIMO.Excel.OpenDocument;
using OfficeIMO.Html;
using OfficeIMO.Markdown;
using OfficeIMO.OpenDocument;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Html;
using OfficeIMO.PowerPoint.OpenDocument;
using OfficeIMO.Rtf;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using OfficeIMO.Word.Markdown;
using OfficeIMO.Word.OpenDocument;
using OfficeIMO.Word.Pdf;
using OfficeIMO.Word.Rtf;
using OfficeIMO.Workflows;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>A conversion saved to a path writes the file type its extension names, as the native document's own save does.</summary>
public sealed class OfficeConversionDestinationFormatTests {
    private static readonly string[] WordExtensions = [".docx", ".docm", ".dotx", ".dotm", ".doc", ".dot"];
    private static readonly string[] ExcelExtensions = [".xlsx", ".xlsm", ".xltx", ".xltm", ".xlam", ".xls", ".xlsb"];
    private static readonly string[] PowerPointExtensions = [".pptx", ".pptm", ".potx", ".potm", ".ppsx", ".ppsm", ".ppam", ".ppt", ".pot", ".pps"];

    private static readonly Dictionary<string, Func<string, bool, Task>> Converters = new() {
        ["Word from HTML"] = (path, wait) => Run(wait, () => Html("<p>Text</p>").SaveAsWord(path), () => Html("<p>Text</p>").SaveAsWordAsync(path)),
        ["Word from Markdown"] = (path, wait) => Run(wait, () => MarkdownDocument.Parse("Text").SaveAsWord(path), () => MarkdownDocument.Parse("Text").SaveAsWordAsync(path)),
        ["Word from RTF"] = (path, wait) => Run(wait, () => Rtf().SaveAsWord(path), () => Rtf().SaveAsWordAsync(path)),
        ["Word from ODT"] = (path, wait) => Run(wait, () => Odt().SaveAsWord(path), () => Odt().SaveAsWordAsync(path)),
        ["Excel from HTML"] = (path, wait) => Run(wait, () => Html(Sheet).SaveAsExcel(path), () => Html(Sheet).SaveAsExcelAsync(path)),
        ["Excel from ODS"] = (path, wait) => Run(wait, () => Ods().SaveAsExcel(path), () => Ods().SaveAsExcelAsync(path)),
        ["Excel from JSON"] = (path, _) => Run(false, () => JsonNode.Parse("[{\"a\":1}]").SaveAsExcel(path), null!),
        ["PowerPoint from HTML"] = (path, wait) => Run(wait, () => Html(Slide).SaveAsPowerPoint(path), () => Html(Slide).SaveAsPowerPointAsync(path)),
        ["PowerPoint from ODP"] = (path, wait) => Run(wait, () => Odp().SaveAsPowerPoint(path), () => Odp().SaveAsPowerPointAsync(path)),
        ["PowerPoint from Markdown"] = (path, wait) => Run(wait, () => MarkdownDocument.Parse("# Title\n\n- Item").SaveAsPowerPoint(path),
            () => MarkdownDocument.Parse("# Title\n\n- Item").SaveAsPowerPointAsync(path)),
    };

    private const string Sheet = "<section class='officeimo-sheet' data-officeimo-sheet='Data'><table><tr><th>A</th></tr><tr><td>1</td></tr></table></section>";
    private const string Slide = "<section class='officeimo-slide' data-officeimo-slide='1'><h1>Title</h1></section>";

    public static TheoryData<string, bool> Cases() {
        var cases = new TheoryData<string, bool>();
        foreach (string converter in Converters.Keys) {
            cases.Add(converter, false);
            if (converter != "Excel from JSON") cases.Add(converter, true); // Data conversions have no asynchronous save.
        }
        return cases;
    }

    [Theory]
    [MemberData(nameof(Cases))]
    public async Task AConversionWritesTheFileTypeOfItsExtension(string converter, bool asynchronous) {
        string family = converter[..converter.IndexOf(' ')];
        string[] extensions = family switch { "Word" => WordExtensions, "Excel" => ExcelExtensions, _ => PowerPointExtensions };
        string refused = family switch { "Word" => ".pdf", "Excel" => ".xlt", _ => ".ppa" };
        string directory = Directory.CreateTempSubdirectory("officeimo-destination-").FullName;
        try {
            foreach (string extension in extensions) {
                string native = Path.Combine(directory, "native" + extension), path = Path.Combine(directory, "converted" + extension);
                SaveNative(family, native);
                try {
                    await Converters[converter](path, asynchronous);
                } catch (OfficeConversionException) when (FileType(native) == "binary") {
                    // The binary writers refuse content they can't hold. Nothing may be left under the name then.
                    Assert.False(File.Exists(path));
                    continue;
                }
                Assert.Equal((extension, FileType(native)), (extension, FileType(path)));
            }

            string target = Path.Combine(directory, "missing", "converted" + refused);
            await Assert.ThrowsAsync<NotSupportedException>(() => Converters[converter](target, asynchronous));
            Assert.False(Directory.Exists(Path.GetDirectoryName(target)));
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Theory]
    [InlineData("Word", ".pdf", "For PDF, install OfficeIMO.Word.Pdf and call SaveAsPdf.")]
    [InlineData("Word", ".odt", "install OfficeIMO.Word.OpenDocument and call SaveAsOdt.")]
    [InlineData("Word", ".epub", "install OfficeIMO.Workflows and call OfficeWorkflow.RegisterConversions() and then OfficeConverter.Convert.")]
    [InlineData("Word", ".xlsx", null)]
    [InlineData("Excel", ".csv", "ToCsv")]
    [InlineData("Excel", ".png", "For PNG, call ToImages.")]
    [InlineData("Excel", ".xlt", null)]
    [InlineData("PowerPoint", ".html", "SaveAsHtml")]
    [InlineData("PowerPoint", ".ppa", null)]
    public async Task ANativeSaveRefusesAnotherFormatsExtension(string family, string extension, string? conversion) {
        string directory = Directory.CreateTempSubdirectory("officeimo-native-").FullName;
        try {
            string target = Path.Combine(directory, "missing", "file" + extension);
            foreach (Func<string, Task> save in NativeSaves(family)) {
                var refused = await Assert.ThrowsAsync<NotSupportedException>(() => save(target));
                if (conversion != null) Assert.Contains(conversion, refused.Message, StringComparison.Ordinal);
                Assert.False(Directory.Exists(Path.GetDirectoryName(target)));
            }
            Assert.Throws<NotSupportedException>(() => {
                switch (family) {
                    case "Word": WordDocument.Create(target).Dispose(); break;
                    case "Excel": ExcelDocument.Create(target).Dispose(); break;
                    default: PowerPointDocument.Create(target).Dispose(); break;
                }
            });
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task ADocumentIsWrittenBackToTheFileItWasLoadedFromWhateverItsName(bool asynchronous) {
        string directory = Directory.CreateTempSubdirectory("officeimo-back-").FullName;
        string path = Path.Combine(directory, "report.txt"), other = Path.Combine(directory, "other.txt");
        try {
            using (WordDocument document = WordDocument.Create()) File.WriteAllBytes(path, document.ToBytes());
            using (WordDocument document = WordDocument.Load(path)) {
                document.AddParagraph("Added");
                if (asynchronous) await document.SaveAsync(); else document.Save();
                Assert.Throws<NotSupportedException>(() => document.SaveCopy(other));
            }
            using (WordDocument document = WordDocument.Load(path)) Assert.Contains(document.Paragraphs, paragraph => paragraph.Text == "Added");

            using (ExcelDocument document = Workbook()) File.WriteAllBytes(path, document.ToBytes());
            using (ExcelDocument document = ExcelDocument.Load(path)) {
                document.AddSheet("Added");
                if (asynchronous) await document.SaveAsync(); else document.Save();
                Assert.Throws<NotSupportedException>(() => document.Save(other));
            }
            using (ExcelDocument document = ExcelDocument.Load(path)) Assert.Equal(2, document.Sheets.Count);

            using (PowerPointDocument document = PowerPointDocument.Create()) File.WriteAllBytes(path, document.ToBytes());
            using (PowerPointDocument document = PowerPointDocument.Load(path)) {
                document.AddSlide();
                if (asynchronous) await document.SaveAsync(); else document.Save();
                Assert.Throws<NotSupportedException>(() => document.SaveCopy(other));
            }
            using (PowerPointDocument document = PowerPointDocument.Load(path)) Assert.Single(document.Slides);
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Theory]
    [InlineData("Word")]
    [InlineData("Excel")]
    [InlineData("PowerPoint")]
    public async Task ANativeSaveAcceptsNeutralNames(string family) {
        string directory = Directory.CreateTempSubdirectory("officeimo-native-").FullName;
        try {
            foreach (string name in new[] { "file", "file.tmp", "file.bak", "file.dat" }) {
                string path = Path.Combine(directory, name);
                foreach (Func<string, Task> save in NativeSaves(family).Take(2)) {
                    await save(path);
                    Assert.Equal(0x50, File.ReadAllBytes(path)[0]);
                }
            }
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    private static readonly Dictionary<string, Action<string>> OtherSaves = new() {
        ["PDF"] = path => { using var pdf = PdfDocument.Create(); pdf.Compose(b => b.Content(c => c.Paragraph("Text"))); pdf.Save(path); },
        ["Markdown"] = path => MarkdownDocument.Parse("Text").Save(path),
        ["CSV"] = path => CsvDocument.Parse("A\n1").Save(path),
        ["ODT"] = path => Odt().Save(path),
        ["Word to PDF"] = path => { using var word = WordDocument.Create(); word.AddParagraph("Text"); word.SaveAsPdf(path); },
        ["Word to HTML"] = path => { using var word = WordDocument.Create(); word.AddParagraph("Text"); word.SaveAsHtml(path); },
    };

    [Theory]
    [InlineData("PDF", "q.docx", "q", "q.tmp")]
    [InlineData("Markdown", "m.html", "m.txt", "m.markdown")]
    [InlineData("CSV", "c.xlsx", "c.tsv", "c.csv.gz")]
    [InlineData("ODT", "d.docx", "d.ott", "d.bak")]
    [InlineData("Word to PDF", "x.docx", "x", "x.tmp")]
    [InlineData("Word to HTML", "x.pdf", "x.htm", "x.tmp")]
    public void EverySaveRefusesTheExtensionOfAnotherFormat(string save, string refused, string accepted, string alsoAccepted) {
        string directory = Directory.CreateTempSubdirectory("officeimo-save-").FullName;
        try {
            string target = Path.Combine(directory, "missing", refused);
            Assert.Throws<NotSupportedException>(() => OtherSaves[save](target));
            Assert.False(Directory.Exists(Path.GetDirectoryName(target)));
            foreach (string name in new[] { accepted, alsoAccepted }) {
                OtherSaves[save](Path.Combine(directory, name));
                Assert.True(File.Exists(Path.Combine(directory, name)), name);
            }
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    /// <summary>Save, SaveAsync, SaveCopy and a password-protected save of one document family.</summary>
    private static Func<string, Task>[] NativeSaves(string family) {
        async Task With<T>(T document, Func<T, Task> save) where T : IDisposable { using (document) await save(document); }
        Task Now(Action save) { save(); return Task.CompletedTask; }
        return family switch {
            "Word" => [
                path => With(WordDocument.Create(), d => Now(() => d.Save(path))), path => With(WordDocument.Create(), d => d.SaveAsync(path)),
                path => With(WordDocument.Create(), d => Now(() => d.SaveCopy(path))), path => With(WordDocument.Create(), d => Now(() => d.Save(path, new() { Password = "p" })))],
            "Excel" => [
                path => With(Workbook(), d => Now(() => d.Save(path))), path => With(Workbook(), d => d.SaveAsync(path)),
                path => With(Workbook(), d => Now(() => d.SaveCopy(path))), path => With(Workbook(), d => Now(() => d.Save(path, new() { Password = "p" })))],
            _ => [
                path => With(PowerPointDocument.Create(), d => Now(() => d.Save(path))), path => With(PowerPointDocument.Create(), d => d.SaveAsync(path)),
                path => With(PowerPointDocument.Create(), d => Now(() => d.SaveCopy(path))), path => With(PowerPointDocument.Create(), d => Now(() => d.Save(path, new() { Password = "p" })))]
        };
    }

    private static ExcelDocument Workbook() { var document = ExcelDocument.Create(); document.AddSheet("Data"); return document; }

    private static async Task Run(bool asynchronous, Func<OfficeConversionReport> save, Func<Task<OfficeConversionReport>> saveAsync) =>
        _ = asynchronous ? await saveAsync() : save();

    private static HtmlConversionDocument Html(string body) => HtmlConversionDocument.Parse("<html><body>" + body + "</body></html>");
    private static RtfDocument Rtf() => RtfDocument.Parse(@"{\rtf1 Text}");
    private static OdtDocument Odt() { var document = OdtDocument.Create(); document.AddParagraph("Text"); return document; }
    private static OdsDocument Ods() { var document = OdsDocument.Create(); document.AddSheet("Data"); return document; }
    private static OdpDocument Odp() { var document = OdpDocument.Create(); document.AddSlide(); return document; }

    private static void SaveNative(string family, string path) {
        switch (family) {
            case "Word": using (WordDocument word = WordDocument.Create()) { word.AddParagraph("Text"); word.Save(path); } break;
            case "Excel": using (ExcelDocument excel = ExcelDocument.Create()) { excel.AddSheet("Data"); excel.Save(path); } break;
            default: using (PowerPointDocument deck = PowerPointDocument.Create()) { deck.AddSlide(); deck.Save(path); } break;
        }
    }

    private static string FileType(string path) {
        using FileStream file = File.OpenRead(path);
        if (file.ReadByte() == 0xD0) return "binary";
        file.Position = 0;
        using var package = new ZipArchive(file, ZipArchiveMode.Read);
        using var reader = new StreamReader(package.GetEntry("[Content_Types].xml")!.Open());
        Match main = Regex.Match(reader.ReadToEnd(), "ContentType=\"([^\"]+\\.main(?:\\+xml)?)\"");
        Assert.True(main.Success, "No main part in " + path);
        return main.Groups[1].Value;
    }

    [Fact]
    public async Task AMissingInputAndAnExistingOutputAreNamedInTheError() {
        string folder = Directory.CreateTempSubdirectory().FullName;
        try {
            string input = Path.Combine(folder, "input.md"), output = Path.Combine(folder, "output.html");
            Assert.Equal(input, Assert.Throws<FileNotFoundException>(() => OfficeConverter.Convert(input, output)).FileName);
            await Assert.ThrowsAsync<FileNotFoundException>(() => OfficeConverter.ConvertAsync(input, output));
            File.WriteAllText(input, "# Title");
            File.WriteAllText(output, "kept");

            var error = Assert.Throws<OfficeConversionException>(() => OfficeConverter.Convert(input, output, new OfficeConversionOptions { FileConflict = OfficeFileConflictPolicy.Fail }));
            Assert.Contains("already exists", error.Message);
            Assert.Equal("kept", File.ReadAllText(output));
        } finally {
            Directory.Delete(folder, recursive: true);
        }
    }
}
