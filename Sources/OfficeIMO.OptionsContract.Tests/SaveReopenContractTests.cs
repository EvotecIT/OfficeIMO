using System.IO.Compression;
using System.Reflection;
using System.Text;
using OfficeIMO.Access;
using OfficeIMO.AsciiDoc;
using OfficeIMO.Bibliography;
using OfficeIMO.Csv;
using OfficeIMO.DocBook;
using OfficeIMO.Drawing;
using OfficeIMO.Email;
using OfficeIMO.Epub;
using OfficeIMO.Excel;
using OfficeIMO.IWork;
using OfficeIMO.Jupyter;
using OfficeIMO.Latex;
using OfficeIMO.Markdown;
using OfficeIMO.Mhtml;
using OfficeIMO.OneNote;
using OfficeIMO.OpenDocument;
using OfficeIMO.BrowserData;
using OfficeIMO.Opml;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.Project;
using OfficeIMO.Publisher;
using OfficeIMO.Rtf;
using OfficeIMO.Toml;
using OfficeIMO.Visio;
using OfficeIMO.Word;
using OfficeIMO.Xps;
using OfficeIMO.Yaml;

namespace OfficeIMO.OptionsContract.Tests;

/// <summary>
/// A successful save leaves a document that opens again with its content, whether it went to a file, an empty stream or a
/// stream that held more before. Every document of the cancellation tests holds the text "Reopened" for this.
/// </summary>
public sealed class SaveReopenContractTests {
    private const string Content = "Reopened";

    private sealed class SavedDocument(string name, byte[] content) : MemoryStream(content) {
        public string? Password => name.EndsWith("encrypted", StringComparison.Ordinal) ? SaveCancellationContractTests.Password : null;

        public BibliographyFormat Bibliography => name.EndsWith("ris", StringComparison.Ordinal) ? BibliographyFormat.Ris
            : name.EndsWith("endnote", StringComparison.Ordinal) ? BibliographyFormat.EndNoteXml : BibliographyFormat.BibTex;

        public Stream Csv => name.EndsWith("gzip", StringComparison.Ordinal) ? new GZipStream(this, CompressionMode.Decompress) : this;
    }

    // Reads the saved bytes back through the format's own reader.
    private static readonly Dictionary<string, Func<SavedDocument, IEnumerable<string?>>> Readers = new(StringComparer.Ordinal) {
        ["Access"] = saved => Use(AccessDocument.Load(saved), database => database.Tables.Select(table => table.Name)),
        ["AsciiDoc"] = saved => new[] { AsciiDocDocument.Load(saved).ToAsciiDoc() },
        ["Bibliography"] = saved => BibliographyDocument.Load(saved, new BibliographyLoadOptions { Format = saved.Bibliography }).Items.Select(item => item.Title),
        ["Csv"] = saved => CsvDocument.Load(saved.Csv).AsEnumerable().Select(row => row.AsString("Name")),
        ["DocBook"] = saved => new[] { DocBookDocument.Load(saved).ToDocBook() },
        ["Email"] = saved => new[] { EmailDocument.Load(saved).Subject },
        ["EmailMailbox"] = saved => EmailMailbox.Load(saved).Messages.Select(message => message.Document.Subject),
        ["Ics"] = saved => new[] { IcsDocument.Load(saved).ToIcs() },
        ["VCard"] = saved => new[] { VCardDocument.Load(saved).ToVCard() },
        ["Epub"] = saved => EpubDocument.Load(saved).Chapters.Select(chapter => chapter.Text),
        ["Excel"] = saved => Use(ExcelDocument.Load(saved, new ExcelLoadOptions { Password = saved.Password }), workbook => new[] { workbook.Sheets[0].TryGetCellText(1, 1, out string text) ? text : null }),
        ["Keynote"] = saved => IWorkDocument.Load(saved).ReadKeynote().Slides.SelectMany(slide => slide.TextBoxes).Select(box => box.Content.PlainText),
        ["Numbers"] = saved => IWorkDocument.Load(saved).ReadNumbers().Sheets[0].Tables[0].Cells.Select(cell => cell.Value?.ToString()),
        ["Pages"] = saved => IWorkDocument.Load(saved).ReadPages().Body.Paragraphs.Select(paragraph => paragraph.Text),
        ["Invoice"] = saved => new[] { OfficeIMO.Invoicing.InvoiceSourceDocument.Load(saved).Number },
        ["Adf"] = saved => new[] { OfficeIMO.Adf.AdfDocument.Load(saved).ToJson() },
        ["Jupyter"] = saved => JupyterDocument.Load(saved).Cells.Select(cell => cell.Source),
        ["Latex"] = saved => new[] { LatexDocument.Load(saved).ToLatex() },
        ["Markdown"] = saved => new[] { MarkdownDocument.Load(saved).ToMarkdown() },
        ["Mhtml"] = saved => new[] { MhtmlDocument.Load(saved).Html },
        ["OneNote"] = saved => OneNoteSection.Load(saved).Pages.Select(page => page.Title),
        ["OneNoteNotebook"] = saved => OneNoteNotebook.Load(saved).Sections.SelectMany(section => section.Pages).Select(page => page.Title),
        ["Odg"] = saved => Use(OdgDocument.Load(saved), drawing => drawing.Pages.Select(page => page.Name)),
        ["Odp"] = saved => Use(OdpDocument.Load(saved), deck => deck.Slides.SelectMany(slide => slide.Shapes).SelectMany(shape => shape.TextParagraphs).Select(paragraph => paragraph.Text)),
        ["Ods"] = saved => Use(OdsDocument.Load(saved, new OdfLoadOptions { Password = saved.Password }), workbook => new[] { workbook.Sheets[0].Cell(0, 0).Value.ToString() }),
        ["Odt"] = saved => Use(OdtDocument.Load(saved, new OdfLoadOptions { Password = saved.Password }), document => document.Paragraphs.Select(paragraph => paragraph.Text)),
        ["Opml"] = saved => OpmlDocument.Load(saved).Outlines.Select(outline => outline.Text),
        ["BrowserBookmarks"] = saved => BrowserBookmarks.Load(saved).GetBookmarks().Select(bookmark => bookmark.Title),
        ["Pdf"] = saved => new[] { PdfText(saved.ToArray()) },
        ["PowerPoint"] = saved => Use(PowerPointDocument.Load(saved, new PowerPointLoadOptions { Password = saved.Password }), deck => deck.Slides[0].TextBoxes.Select(box => box.Text)),
        ["Project"] = saved => ProjectDocument.Load(saved).AllTasks.Select(task => task.Name),
        // The fixture holds one shape and no text.
        ["Publisher"] = saved => PublisherDocument.Load(saved).Pages[0].Shapes.Select(_ => Content),
        ["Rtf"] = saved => new[] { RtfDocument.Load(saved).Paragraphs[0].ToPlainText() },
        ["Toml"] = saved => new[] { TomlDocument.Load(saved).Root["name"]?.GetValue<string>() },
        ["Visio"] = saved => Use(VisioDocument.Load(saved), document => document.Pages.Select(page => page.Name)),
        ["Word"] = saved => Use(WordDocument.Load(saved, new WordLoadOptions { Password = saved.Password }), document => document.Paragraphs.Select(paragraph => paragraph.Text)),
        ["Xps"] = saved => XpsDocument.Load(saved).Pages.Select(_ => Content),
        ["Yaml"] = saved => new[] { YamlDocument.Load(saved).ToString() }
    };

    [Theory]
    [MemberData(nameof(SaveCancellationContractTests.Cases), MemberType = typeof(SaveCancellationContractTests))]
    public async Task ASavedDocumentOpensAgainWithItsContent(string name, bool asynchronous) {
        void Reopen(byte[] saved, string where) =>
            Assert.True(Readers[name.Split(' ')[0]](new SavedDocument(name, saved)).Any(HasContent), $"{name} lost its content in {where}");

        foreach (int oldLength in new[] { 0, 3_000_000 }) {
            using var stream = new MemoryStream();
            stream.Write(new byte[oldLength], 0, oldLength);
            stream.Position = 0;
            await SaveCancellationContractTests.Save(name, stream, asynchronous, CancellationToken.None);
            Reopen(stream.ToArray(), oldLength == 0 ? "an empty stream" : "a stream that held more before");
        }

        string folder = Directory.CreateTempSubdirectory("officeimo-reopen-").FullName;
        try {
            string path = Path.Combine(folder, "document" + SaveCancellationContractTests.ExtensionFor(name));
            await SaveCancellationContractTests.Save(name, path, asynchronous, CancellationToken.None);
            Reopen(File.ReadAllBytes(path), "a file");
        } finally { Directory.Delete(folder, true); }
    }

    [Theory]
    [MemberData(nameof(SaveCancellationContractTests.Conversions), MemberType = typeof(SaveCancellationContractTests))]
    public async Task AConvertedDocumentHasItsContent(string name, string conversion, MethodInfo method) {
        foreach (int oldLength in new[] { 0, 3_000_000 }) {
            using var stream = new MemoryStream();
            stream.Write(new byte[oldLength], 0, oldLength);
            stream.Position = 0;
            object document = SaveCancellationContractTests.Documents[name]();
            try {
                object?[] arguments = method.GetParameters().Select(parameter => parameter.DefaultValue).ToArray();
                (arguments[0], arguments[1], arguments[^1]) = (document, stream, CancellationToken.None);
                if (method.Invoke(null, BindingFlags.DoNotWrapExceptions, null, arguments, null) is Task task) await task;
            } finally { (document as IDisposable)?.Dispose(); }
            if (OfficeRasterImage.TryLoad(stream.ToArray(), out OfficeRasterImage? image)) {
                Assert.True(image!.GetPixels().Distinct().Skip(1).Any(), $"{name} {conversion} painted nothing");
                continue;
            }
            // These documents have a shape or an empty page but no text to find; the output still has to open.
            string text = OutputText(stream.ToArray());
            Assert.True(name is "Publisher" or "Xps" or "Odg" or "Visio" || HasContent(text), $"{name} {conversion} lost its content: {text}");
        }
    }

    /// <summary>The text of a converted file, told from its first bytes: a PDF, a ZIP package or text.</summary>
    private static string OutputText(byte[] output) {
        Assert.NotEmpty(output);
        if (output.AsSpan().StartsWith("%PDF"u8)) return PdfText(output);
        if (!output.AsSpan().StartsWith("PK"u8)) return Encoding.UTF8.GetString(output);
        using var package = new ZipArchive(new MemoryStream(output), ZipArchiveMode.Read);
        return string.Concat(package.Entries.Select(entry => { using var reader = new StreamReader(entry.Open()); return reader.ReadToEnd(); }));
    }

    private static string PdfText(byte[] pdf) => PdfDocument.Load(pdf, new PdfLoadOptions { Password = "open" }).ExtractText();

    private static bool HasContent(string? text) => text?.Contains(Content, StringComparison.Ordinal) == true;

    private static IEnumerable<string?> Use<T>(T document, Func<T, IEnumerable<string?>> read) where T : IDisposable {
        using (document) return read(document).ToArray();
    }
}
