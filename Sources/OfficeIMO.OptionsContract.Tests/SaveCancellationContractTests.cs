using System.Reflection;
using OfficeIMO.Access;
using OfficeIMO.AsciiDoc;
using OfficeIMO.Bibliography;
using OfficeIMO.Csv;
using OfficeIMO.DocBook;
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
/// Canceling a save to a stream that can seek leaves the old content untouched or a complete document, never a cut-off one.
/// A stream that can't seek gets nothing more after the write during which the save was canceled.
/// </summary>
public sealed class SaveCancellationContractTests {
    internal static readonly Dictionary<string, Func<object>> Documents = new(StringComparer.Ordinal) {
        ["Access"] = () => With(AccessDocument.Create(), database => database.Tables.Add("Reopened").Columns.Add("Name", AccessDataType.ShortText)),
        ["AsciiDoc"] = () => AsciiDocDocument.Parse("= Title\n\nReopened").Document,
        ["Bibliography"] = () => BibliographyDocument.Parse("@book{one, title = {Reopened}}", BibliographyFormat.BibTex).Document,
        ["Csv"] = () => CsvDocument.Parse("Name,Value\nReopened,1\n"),
        ["DocBook"] = () => With(DocBookDocument.CreateArticle(), article => article.AddParagraph("Reopened")),
        ["Email"] = () => new EmailDocument { Subject = "Reopened" },
        ["EmailMailbox"] = () => With(new EmailMailbox(), mailbox => mailbox.Messages.Add(new EmailMailboxEntry(new EmailDocument { Subject = "Reopened" }))),
        ["Ics"] = () => With(new IcsDocument(), calendar => calendar.AddCalendar().SetProperty("X-WR-CALNAME", "Reopened")),
        ["VCard"] = () => With(new VCardDocument(), cards => cards.AddCard().SetProperty("FN", "Reopened")),
        ["Epub"] = () => With(EpubPublication.Create("Title"), book => book.AddChapter("one", "EPUB/one.xhtml", "One", "<p>Reopened</p>")),
        ["Excel"] = () => With(ExcelDocument.Create(), workbook => workbook.AddSheet("Data").SetHyperlink(1, 1, "https://example.com", "Reopened")),
        ["Keynote"] = () => With(IWorkKeynoteDocument.Create(), deck => deck.AddSlide().AddText("Reopened", 40, 40, 400, 60)),
        ["Numbers"] = () => With(IWorkNumbersDocument.Create(), book => book.AddSheet("Data").AddTable(IWorkTableData.Create(2, 3).SetText(1, 1, "Reopened"))),
        ["Pages"] = () => With(IWorkPagesDocument.Create(), document => document.AddParagraph("Reopened")),
        ["Jupyter"] = () => JupyterDocument.Load(System.Text.Encoding.UTF8.GetBytes("""{"cells":[{"cell_type":"markdown","metadata":{},"source":"Reopened"}],"metadata":{},"nbformat":4,"nbformat_minor":4}""")),
        ["Latex"] = () => LatexDocument.Parse("\\documentclass{article}\\begin{document}Reopened\\end{document}").Document,
        ["Markdown"] = () => MarkdownDocument.Parse("# Reopened"),
        ["Mhtml"] = () => new MhtmlDocument("<p>Reopened</p>"),
        ["OneNote"] = () => With(OneNoteSection.Create(), section => section.Pages.Add(new OneNotePage { Title = "Reopened" })),
        ["Odg"] = () => With(OdgDocument.Create(), drawing => drawing.AddPage("Reopened")),
        ["Odp"] = () => With(OdpPresentation.Create(), deck => deck.AddSlide().AddTextBox(OdfRect.FromCentimeters(1, 1, 8, 2), "Reopened")),
        ["Ods"] = () => With(OdsDocument.Create(), workbook => workbook.AddSheet("Data").Cell(0, 0).Text("Reopened")),
        ["Odt"] = () => With(OdtDocument.Create(), document => document.AddParagraph("Reopened")),
        ["Opml"] = () => With(OpmlDocument.Create(), outline => outline.AddOutline("Reopened")),
        ["Pdf"] = () => With(PdfDocument.Create(), document => document.Content.Table(new[] { new[] { "Name", "Value" }, new[] { "Reopened", "1" }, new[] { "Other", "2" } })),
        ["PowerPoint"] = () => With(PowerPointDocument.Create(), deck => deck.AddSlide().AddTextBox("Reopened")),
        ["Project"] = () => With(ProjectDocument.Create(), project => project.Tasks.Add("Reopened")),
        ["Publisher"] = () => PublisherDocument.Load(Path.Combine(AppContext.BaseDirectory, "Fixtures", "native-rectangle.pub")),
        ["Rtf"] = () => RtfWithText(),
        ["Toml"] = () => TomlDocument.Parse("name = \"Reopened\""),
        ["Visio"] = () => With(VisioDocument.Create(), document => document.AddPage("Reopened").AddRectangle(OfficeLength.Inches(2), OfficeLength.Inches(2), OfficeLength.Inches(2), OfficeLength.Inches(1), "Shape")),
        ["Word"] = () => WordWithText(),
        ["Xps"] = () => With(XpsDocument.Create(), document => document.AddPage()),
        ["Yaml"] = () => YamlDocument.Parse("name: Reopened")
    };

    // Formats and protections that are written by their own code.
    private static readonly Dictionary<string, Func<OfficeOutputOptions>> Variants = new(StringComparer.Ordinal) {
        ["Access mdb"] = () => new AccessSaveOptions { Format = AccessFileFormat.Mdb },
        ["Email msg"] = () => new EmailSaveOptions { Format = EmailFileFormat.OutlookMsg },
        ["Excel xls"] = () => new ExcelSaveOptions { Format = ExcelFileFormat.Xls },
        ["Excel xlsb"] = () => new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb },
        ["Pdf encrypted"] = () => new PdfSaveOptions { Encryption = new PdfStandardEncryptionOptions("open") },
        ["Pdf lossy"] = () => new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report },
        ["PowerPoint ppt"] = () => new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt },
        ["Word doc"] = () => new WordSaveOptions { Format = WordFileFormat.Doc }
    };

    public static IEnumerable<object[]> Cases() =>
        from document in Documents.Keys.Concat(Variants.Keys) from asynchronous in new[] { false, true } select new object[] { document, asynchronous };

    [Theory]
    [MemberData(nameof(Cases))]
    public Task ACanceledStreamSaveNeverLeavesACutOffDocument(string name, bool asynchronous) =>
        CheckEveryMoment(name + (asynchronous ? " async" : ""), (stream, token) => Save(name, stream, asynchronous, token));

    public static IEnumerable<object[]> Conversions() =>
        from document in Documents
        let type = document.Value().GetType()
        from method in OptionsContractTests.PublicMethods()
        where method.IsStatic && method.Name.StartsWith("SaveAs", StringComparison.Ordinal) && !method.IsGenericMethod
        let parameters = method.GetParameters()
        where parameters.Length > 2 && parameters[0].ParameterType == type && parameters[1].ParameterType == typeof(Stream)
            && parameters[^1].ParameterType == typeof(CancellationToken) && parameters.Skip(2).All(parameter => parameter.HasDefaultValue)
        select new object[] { document.Key, method.DeclaringType!.Name + "." + method.Name, method };

    [Theory]
    [MemberData(nameof(Conversions))]
    public Task ACanceledStreamConversionNeverLeavesACutOffDocument(string name, string conversion, MethodInfo method) =>
        CheckEveryMoment(name + " " + conversion, async (stream, token) => {
            object document = Documents[name]();
            try {
                object?[] arguments = method.GetParameters().Select(parameter => parameter.DefaultValue).ToArray();
                (arguments[0], arguments[1], arguments[^1]) = (document, stream, token);
                if (method.Invoke(null, BindingFlags.DoNotWrapExceptions, null, arguments, null) is Task task) await task;
            } finally { (document as IDisposable)?.Dispose(); }
        });

    private static WordDocument WordWithText() {
        WordDocument document = WordDocument.Create();
        document.AddParagraph("Reopened");
        return document;
    }

    private static RtfDocument RtfWithText() {
        RtfDocument document = RtfDocument.Create();
        document.AddParagraph("Reopened");
        return document;
    }

    private static async Task CheckForwardOnly(string name, Func<Stream, CancellationToken, Task> save) {
        using var cancellation = new CancellationTokenSource();
        using var stream = new CancelingStream(Array.Empty<byte>(), 1, cancellation) { ForwardOnly = true };
        Exception? failure = await Record.ExceptionAsync(() => save(stream, cancellation.Token));
        for (; failure is OfficeConversionException; failure = failure.InnerException) { }
        Assert.True(failure is OperationCanceledException, $"{name} ended with {failure?.GetType().Name ?? "success"} after a cancellation during its first write");
        Assert.True(stream.Changes == 1, $"{name} wrote {stream.Changes - 1} more times to a stream that can't seek after the cancellation");
    }

    private static async Task CheckEveryMoment(string name, Func<Stream, CancellationToken, Task> save) {
        await CheckForwardOnly(name, save);
        foreach (int oldLength in new[] { 0, 3_000_000 }) {
            byte[] old = Enumerable.Repeat((byte)0x55, oldLength).ToArray();
            using var complete = new CancelingStream(old, int.MaxValue, null);
            await save(complete, CancellationToken.None);
            if (oldLength > 0) Assert.True(complete.Length < oldLength, name + " kept old content after the new document");

            foreach (int cancelAt in new[] { 0, 1, complete.Changes / 2, complete.Changes }.Distinct()) {
                using var cancellation = new CancellationTokenSource();
                using var stream = new CancelingStream(old, cancelAt, cancellation);
                if (cancelAt == 0) cancellation.Cancel();
                string when = $"{name}, {oldLength} old bytes, canceled at change {cancelAt} of {complete.Changes}";
                try {
                    await save(stream, cancellation.Token);
                    Assert.True(cancelAt > 0, when + " ignored a token canceled before the save");
                    Assert.True(Math.Abs(complete.Length - stream.Length) < 64, when + " reported success for an incomplete document");
                } catch (OperationCanceledException) {
                    Assert.True(old.AsSpan().SequenceEqual(stream.ToArray()), when + " changed the stream");
                }
            }
        }
    }

    // Path saves check the extension for these; the others write any file.
    internal static readonly Dictionary<string, string> Extensions = new(StringComparer.Ordinal) {
        ["Access"] = ".accdb", ["Access mdb"] = ".mdb", ["Email"] = ".eml", ["Email msg"] = ".msg", ["Epub"] = ".epub", ["Excel"] = ".xlsx", ["Excel xls"] = ".xls",
        ["Excel xlsb"] = ".xlsb", ["Keynote"] = ".key", ["Numbers"] = ".numbers", ["Pages"] = ".pages", ["PowerPoint"] = ".pptx", ["PowerPoint ppt"] = ".ppt",
        ["Project"] = ".xml", ["Publisher"] = ".pub", ["Visio"] = ".vsdx", ["Word"] = ".docx", ["Word doc"] = ".doc"
    };

    [Theory]
    [MemberData(nameof(Cases))]
    public async Task ASaveOverTheSizeLimitKeepsTheOldContent(string name, bool asynchronous) {
        using var complete = new MemoryStream();
        await Save(name, complete, asynchronous, CancellationToken.None);
        Assert.True(complete.Length > 1, name + " needs content to exceed a limit");
        OfficeOutputOptions limited = Limited(name, complete.Length / 2);

        async Task Refuse(object target, Func<byte[]> content, byte[] old) {
            Exception failure = await Assert.ThrowsAnyAsync<Exception>(() => Save(name, target, asynchronous, CancellationToken.None, limited));
            Assert.True(failure is OfficeLimitExceededException { LimitName: "MaxOutputBytes" }, name + " threw " + failure);
            Assert.True(old.AsSpan().SequenceEqual(content()), $"{name} changed the {(target is string ? "file" : "stream")}");
        }

        byte[] old = Enumerable.Repeat((byte)0x55, 100_000).ToArray();
        foreach (byte[] before in new[] { Array.Empty<byte>(), old }) {
            using var stream = new MemoryStream();
            stream.Write(before, 0, before.Length);
            stream.Position = 0;
            await Refuse(stream, stream.ToArray, before);
        }

        string folder = Directory.CreateTempSubdirectory("officeimo-limit-").FullName;
        try {
            string path = Path.Combine(folder, "document" + (Extensions.TryGetValue(name, out string? extension) ? extension : ".out"));
            File.WriteAllBytes(path, old);
            await Refuse(path, () => File.ReadAllBytes(path), old);
            Assert.Equal(path, Assert.Single(Directory.GetFileSystemEntries(folder)));
        } finally { Directory.Delete(folder, true); }
    }

    private static OfficeOutputOptions Limited(string name, long maximumBytes) {
        OfficeOutputOptions options;
        if (Variants.TryGetValue(name, out Func<OfficeOutputOptions>? variant)) options = variant();
        else {
            object document = Documents[name]();
            Type type = document.GetType().GetMethods().Where(method => method.Name == "Save").Select(method => method.GetParameters())
                .First(parameters => parameters.Length == 3 && parameters[0].ParameterType == typeof(Stream)
                    && typeof(OfficeOutputOptions).IsAssignableFrom(parameters[1].ParameterType))[1].ParameterType;
            (document as IDisposable)?.Dispose();
            options = (OfficeOutputOptions)Activator.CreateInstance(type)!;
        }
        (options.MaxOutputBytes, options.LossPolicy, options.FileConflict) = (maximumBytes, OfficeLossPolicy.Report, OfficeFileConflictPolicy.Replace);
        return options;
    }

    [Fact]
    public void EveryDocumentTypeIsCovered() {
        // An edit session needs a native iWork source and saves through the same code as the iWork documents.
        Type[] covered = Documents.Values.Select(create => create().GetType()).Append(typeof(IWorkNativeEditSession)).ToArray();
        Assert.Empty(SaveContractTests.DocumentTypes().Where(type => !type.IsAbstract && !covered.Contains(type)).Select(type => type.FullName));
    }

    internal static async Task Save(string name, dynamic target, bool asynchronous, CancellationToken token, OfficeOutputOptions? limited = null) {
        dynamic document = Documents[name.Split(' ')[0]]();
        dynamic? options = limited ?? (Variants.TryGetValue(name, out Func<OfficeOutputOptions>? variant) ? variant() : null);
        try {
            if (asynchronous) await document.SaveAsync(target, options, token);
            else document.Save(target, options, token);
        } finally { (document as IDisposable)?.Dispose(); }
    }

    private static T With<T>(T document, Action<T> fill) {
        fill(document);
        return document;
    }

    /// <summary>Cancels the token at the given change of its content, where a change is a write or a new length.</summary>
    private sealed class CancelingStream : MemoryStream {
        private readonly int _cancelAt;
        private readonly CancellationTokenSource? _cancellation;

        public CancelingStream(byte[] content, int cancelAt, CancellationTokenSource? cancellation) {
            base.Write(content, 0, content.Length);
            Position = 0;
            (_cancelAt, _cancellation) = (cancelAt, cancellation);
        }

        public int Changes { get; private set; }

        public bool ForwardOnly { get; init; }

        // MemoryStream reads its own length while it grows.
        private bool _writing;

        public override bool CanSeek => !ForwardOnly;

        public override long Length => ForwardOnly && !_writing ? throw new NotSupportedException() : base.Length;

        public override long Position {
            get => ForwardOnly && !_writing ? throw new NotSupportedException() : base.Position;
            set { if (ForwardOnly && !_writing) throw new NotSupportedException(); base.Position = value; }
        }

        public override void SetLength(long value) { base.SetLength(value); Changed(); }
        public override void Write(byte[] buffer, int offset, int count) {
            _writing = true;
            try { base.Write(buffer, offset, count); } finally { _writing = false; }
            Changed();
        }

        public override void Write(ReadOnlySpan<byte> buffer) => Write(buffer.ToArray(), 0, buffer.Length);
        public override void WriteByte(byte value) => Write(new[] { value }, 0, 1);

        public override Task WriteAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            Write(buffer, offset, count);
            return Task.CompletedTask;
        }

        public override ValueTask WriteAsync(ReadOnlyMemory<byte> buffer, CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            Write(buffer.Span);
            return default;
        }

        private void Changed() {
            if (++Changes == _cancelAt) _cancellation?.Cancel();
        }
    }
}
