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
/// </summary>
public sealed class SaveCancellationContractTests {
    private static readonly Dictionary<string, Func<object>> Documents = new(StringComparer.Ordinal) {
        ["Access"] = () => AccessDocument.Create(),
        ["AsciiDoc"] = () => AsciiDocDocument.Parse("= Title\n\nText").Document,
        ["Bibliography"] = () => new BibliographyDocument(BibliographyFormat.BibTex),
        ["Csv"] = () => CsvDocument.Parse("Name,Value\nOne,1\n"),
        ["DocBook"] = () => DocBookDocument.CreateArticle(),
        ["Email"] = () => new EmailDocument { Subject = "Subject" },
        ["EmailMailbox"] = () => new EmailMailbox(),
        ["Ics"] = () => new IcsDocument(),
        ["VCard"] = () => new VCardDocument(),
        ["Epub"] = () => With(EpubPublication.Create("Title"), book => book.AddChapter("one", "EPUB/one.xhtml", "One", "<p>Text</p>")),
        ["Excel"] = () => With(ExcelDocument.Create(), workbook => workbook.AddSheet("Data").SetHyperlink(1, 1, "https://example.com", "Text")),
        ["Keynote"] = () => With(IWorkKeynoteDocument.Create(), deck => deck.AddSlide()),
        ["Numbers"] = () => With(IWorkNumbersDocument.Create(), book => book.AddSheet("Data").AddTable(IWorkTableData.Create(2, 3).SetNumber(1, 1, 24))),
        ["Pages"] = () => With(IWorkPagesDocument.Create(), document => document.AddParagraph("Text")),
        ["Jupyter"] = () => JupyterDocument.Create(),
        ["Latex"] = () => LatexDocument.Parse("\\documentclass{article}\\begin{document}Text\\end{document}").Document,
        ["Markdown"] = () => MarkdownDocument.Parse("# Title"),
        ["Mhtml"] = () => new MhtmlDocument("<p>Text</p>"),
        ["OneNote"] = () => OneNoteSection.Create(),
        ["Odg"] = () => With(OdgDocument.Create(), drawing => drawing.AddPage()),
        ["Odp"] = () => OdpPresentation.Create(),
        ["Ods"] = () => OdsDocument.Create(),
        ["Odt"] = () => OdtDocument.Create(),
        ["Opml"] = () => OpmlDocument.Create(),
        ["Pdf"] = () => With(PdfDocument.Create(), document => document.Content.Paragraph(paragraph => paragraph.AddText("Text"))),
        ["PowerPoint"] = () => PowerPointDocument.Create(),
        ["Project"] = () => ProjectDocument.Create(),
        ["Publisher"] = () => PublisherDocument.Load(Path.Combine(AppContext.BaseDirectory, "Fixtures", "native-rectangle.pub")),
        ["Rtf"] = () => RtfDocument.Create(),
        ["Toml"] = () => TomlDocument.Parse("name = 1"),
        ["Visio"] = () => With(VisioDocument.Create(), document => document.AddPage("Page")),
        ["Word"] = () => WordDocument.Create(),
        ["Xps"] = () => With(XpsDocument.Create(), document => document.AddPage()),
        ["Yaml"] = () => YamlDocument.Parse("name: 1")
    };

    // Formats and protections that are written by their own code.
    private static readonly Dictionary<string, OfficeOutputOptions> Variants = new(StringComparer.Ordinal) {
        ["Access mdb"] = new AccessSaveOptions { Format = AccessFileFormat.Mdb },
        ["Email msg"] = new EmailSaveOptions { Format = EmailFileFormat.OutlookMsg },
        ["Excel xls"] = new ExcelSaveOptions { Format = ExcelFileFormat.Xls },
        ["Excel xlsb"] = new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb },
        ["Pdf encrypted"] = new PdfSaveOptions { Encryption = new PdfStandardEncryptionOptions("open") },
        ["Pdf lossy"] = new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report },
        ["PowerPoint ppt"] = new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt },
        ["Word doc"] = new WordSaveOptions { Format = WordFileFormat.Doc }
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

    private static async Task CheckEveryMoment(string name, Func<Stream, CancellationToken, Task> save) {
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

    // These writers still refuse oversized output with their own exception.
    private static readonly string[] OwnLimitFailures = { "Access", "Epub", "Keynote", "Numbers", "Pages", "Pdf", "Project", "Publisher" };

    public static IEnumerable<object[]> LimitedSaves() =>
        from document in Documents.Keys from asynchronous in new[] { false, true } select new object[] { document, asynchronous };

    [Theory]
    [MemberData(nameof(LimitedSaves))]
    public async Task AStreamSaveOverTheSizeLimitLeavesTheStreamAsItWas(string name, bool asynchronous) {
        using var complete = new MemoryStream();
        await Save(name, complete, asynchronous, CancellationToken.None);
        if (complete.Length < 2) return; // An empty document has no size to exceed.
        object document = Documents[name]();
        MethodInfo save = document.GetType().GetMethods().First(method => method.Name == "Save" && method.GetParameters() is { Length: 3 } parameters
            && parameters[0].ParameterType == typeof(Stream) && typeof(OfficeOutputOptions).IsAssignableFrom(parameters[1].ParameterType));
        var options = (OfficeOutputOptions)Activator.CreateInstance(save.GetParameters()[1].ParameterType)!;
        (options.MaxOutputBytes, options.LossPolicy) = (complete.Length / 2, OfficeLossPolicy.Report);
        (document as IDisposable)?.Dispose();
        foreach (int oldLength in new[] { 0, 100_000 }) {
            byte[] old = Enumerable.Repeat((byte)0x55, oldLength).ToArray();
            using var stream = new MemoryStream();
            stream.Write(old, 0, old.Length);
            stream.Position = 0;

            Exception failure = await Assert.ThrowsAnyAsync<Exception>(() => Save(name, stream, asynchronous, CancellationToken.None, options));

            Assert.True(failure is OfficeLimitExceededException { LimitName: "MaxOutputBytes" } || OwnLimitFailures.Contains(name), name + " threw " + failure.GetType());
            Assert.True(old.AsSpan().SequenceEqual(stream.ToArray()), name + " changed the stream");
        }
    }

    [Fact]
    public void EveryDocumentTypeIsCovered() {
        // An edit session needs a native iWork source and saves through the same code as the iWork documents.
        Type[] covered = Documents.Values.Select(create => create().GetType()).Append(typeof(IWorkNativeEditSession)).ToArray();
        Assert.Empty(SaveContractTests.DocumentTypes().Where(type => !type.IsAbstract && !covered.Contains(type)).Select(type => type.FullName));
    }

    private static async Task Save(string name, Stream stream, bool asynchronous, CancellationToken token, OfficeOutputOptions? limited = null) {
        dynamic document = Documents[name.Split(' ')[0]]();
        dynamic? options = Variants.TryGetValue(name, out OfficeOutputOptions? variant) ? variant : limited;
        try {
            if (asynchronous) await document.SaveAsync(stream, options, token);
            else document.Save(stream, options, token);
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

        public override void SetLength(long value) { base.SetLength(value); Changed(); }
        public override void Write(byte[] buffer, int offset, int count) { base.Write(buffer, offset, count); Changed(); }
        public override void Write(ReadOnlySpan<byte> buffer) { base.Write(buffer.ToArray(), 0, buffer.Length); Changed(); }
        public override void WriteByte(byte value) { base.WriteByte(value); Changed(); }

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
            if (_cancellation != null && ++Changes == _cancelAt) _cancellation.Cancel();
            else if (_cancellation == null) Changes++;
        }
    }
}
