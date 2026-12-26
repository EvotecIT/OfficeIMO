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
using OfficeIMO.Invoicing;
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
/// Canceling a save to a stream that can seek leaves the old content untouched or a complete document, never a cut-off one.
/// A stream that can't seek gets nothing more after the write during which the save was canceled.
/// </summary>
public sealed class SaveCancellationContractTests {
    internal static readonly Dictionary<string, Func<object>> Documents = new(StringComparer.Ordinal) {
        ["Access"] = () => With(AccessDocument.Create(), database => database.Tables.Add("Reopened").Columns.Add("Name", AccessDataType.ShortText)),
        ["Adf"] = () => OfficeIMO.Adf.AdfDocument.Parse("{\"version\":1,\"type\":\"doc\",\"content\":[{\"type\":\"paragraph\",\"content\":[{\"type\":\"text\",\"text\":\"Reopened\"}]}]}"),
        ["AsciiDoc"] = () => AsciiDocDocument.Parse("= Title\n\nReopened"),
        ["Bibliography"] = () => BibliographyDocument.Parse("@book{one, title = {Reopened}}", new BibliographyLoadOptions { Format = BibliographyFormat.BibTex }),
        ["Csv"] = () => CsvDocument.Parse("Name,Value\nReopened,1\n"),
        ["DocBook"] = () => With(DocBookDocument.Create(), article => article.AddParagraph("Reopened")),
        ["Email"] = () => EmailDocument.Create().Subject("Reopened"),
        ["EmailMailbox"] = () => With(EmailMailbox.Create(), mailbox => mailbox.AddMessage(new EmailMailboxEntry(EmailDocument.Create().Subject("Reopened")))),
        ["Ics"] = () => With(IcsDocument.Create(), calendar => calendar.AddCalendar().SetProperty("X-WR-CALNAME", "Reopened")),
        ["VCard"] = () => With(VCardDocument.Create(), cards => cards.AddCard().SetProperty("FN", "Reopened")),
        ["Epub"] = () => With(EpubPublication.Create(new EpubPublicationCreateOptions { Title = "Title" }), book => book.AddChapter("one", "EPUB/one.xhtml", "One", "<p>Reopened</p>")),
        // Data conversions read row 1 as the header, so the text is in a data row too.
        ["Excel"] = () => With(ExcelDocument.Create(), workbook => {
            ExcelSheet sheet = workbook.AddSheet("Data");
            sheet.AddHyperlink(1, 1, new Uri("https://example.com"), new OfficeIMO.Excel.ExcelHyperlinkOptions { Display = "Reopened" });
            sheet.SetValues(new[] { (2, 1, (object)"Reopened") });
        }),
        ["Keynote"] = () => With(IWorkKeynoteDocument.Create(), deck => deck.AddSlide().AddText("Reopened", OfficeLength.Points(40), OfficeLength.Points(40), OfficeLength.Points(400), OfficeLength.Points(60))),
        ["Numbers"] = () => With(IWorkNumbersDocument.Create(), book => book.AddSheet("Data").AddTable(IWorkTableData.Create(2, 3).SetText(1, 1, "Reopened"))),
        ["Pages"] = () => With(IWorkPagesDocument.Create(), document => document.AddParagraph("Reopened")),
        ["Invoice"] = () => InvoiceSourceDocument.Load(System.Text.Encoding.UTF8.GetBytes(
            "<rsm:CrossIndustryInvoice xmlns:rsm=\"urn:un:unece:uncefact:data:standard:CrossIndustryInvoice:100\" " +
            "xmlns:ram=\"urn:un:unece:uncefact:data:standard:ReusableAggregateBusinessInformationEntity:100\">" +
            "<rsm:ExchangedDocument><ram:ID>Reopened</ram:ID></rsm:ExchangedDocument></rsm:CrossIndustryInvoice>")),
        ["Jupyter"] = () => JupyterDocument.Load(System.Text.Encoding.UTF8.GetBytes("""{"cells":[{"cell_type":"markdown","metadata":{},"source":"Reopened"}],"metadata":{},"nbformat":4,"nbformat_minor":4}""")),
        ["Latex"] = () => LatexDocument.Parse("\\documentclass{article}\\begin{document}Reopened\\end{document}"),
        ["Markdown"] = () => MarkdownDocument.Parse("# Reopened"),
        ["Mhtml"] = () => MhtmlDocument.Create("<p>Reopened</p>"),
        ["OneNote"] = () => With(OneNoteSection.Create(), section => section.AddPage(new OneNotePage { Title = "Reopened" })),
        ["OneNoteNotebook"] = () => With(OneNoteNotebook.Create(), notebook => notebook.AddSection(With(OneNoteSection.Create(), section => section.AddPage(new OneNotePage { Title = "Reopened" })))),
        ["Odg"] = () => With(OdgDocument.Create(), drawing => drawing.AddPage("Reopened")),
        ["Odp"] = () => With(OdpDocument.Create(), deck => deck.AddSlide().AddTextBox(new OfficeRect(OfficeLength.Centimeters(1), OfficeLength.Centimeters(1), OfficeLength.Centimeters(8), OfficeLength.Centimeters(2)), "Reopened")),
        ["Ods"] = () => With(OdsDocument.Create(), workbook => workbook.AddSheet("Data").Cell(0, 0).Text("Reopened")),
        ["Odt"] = () => With(OdtDocument.Create(), document => document.AddParagraph("Reopened")),
        ["Opml"] = () => With(OpmlDocument.Create(), outline => outline.AddOutline("Reopened")),
        ["BrowserBookmarks"] = () => With(BrowserBookmarks.Create(), bookmarks => bookmarks.Toolbar.AddBookmark("Reopened", "https://example.com/")),
        ["Pdf"] = () => With(PdfDocument.Create(), document => document.Content.Table(new[] { new[] { "Name", "Value" }, new[] { "Reopened", "1" }, new[] { "Other", "2" } })),
        ["PowerPoint"] = () => With(PowerPointDocument.Create(), deck => deck.AddSlide().AddTextBox("Reopened")),
        ["Project"] = () => With(ProjectDocument.Create(), project => {
            project.Settings.StartDate = new DateTime(2026, 1, 5, 8, 0, 0);
            project.Settings.Calendar = project.Calendars.AddStandardWorkingWeek("Standard");
            project.Tasks.Add("Reopened");
        }),
        ["Publisher"] = () => PublisherDocument.Load(Path.Combine(AppContext.BaseDirectory, "Fixtures", "native-rectangle.pub")),
        ["Rtf"] = () => RtfWithText(),
        ["Toml"] = () => TomlDocument.Parse("name = \"Reopened\""),
        ["Visio"] = () => With(VisioDocument.Create(), document => document.AddPage("Reopened").AddRectangle(OfficeLength.Inches(2), OfficeLength.Inches(2), OfficeLength.Inches(2), OfficeLength.Inches(1), "Shape")),
        ["Word"] = () => WordWithText(),
        ["Xps"] = () => With(XpsDocument.Create(), document => document.AddPage()),
        ["Yaml"] = () => YamlDocument.Parse("name: Reopened")
    };

    internal const string Password = "open";

    /// <summary>A save that runs other writing code than a new document in its default format: other options, or a document opened from a file.</summary>
    private sealed record Variant(Func<OfficeOutputOptions?> Options, Func<object>? Document = null);

    private static readonly byte[] Pixel = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==");

    private static readonly Dictionary<string, Variant> Variants = new(StringComparer.Ordinal) {
        ["Access mdb"] = new(() => new AccessSaveOptions { Format = AccessFileFormat.Mdb }),
        ["Access opened"] = new(() => null, () => Opened("Access")),
        ["Access edited"] = new(() => null, () => Opened("Access", AddTable)),
        ["Bibliography ris"] = new(() => new BibliographySaveOptions { Format = BibliographyFormat.Ris }),
        ["Bibliography endnote"] = new(() => new BibliographySaveOptions { Format = BibliographyFormat.EndNoteXml }),
        ["Csv gzip"] = new(() => new CsvSaveOptions { CompressionType = CsvCompressionType.GZip }),
        ["Email msg"] = new(() => new EmailSaveOptions { Format = EmailFileFormat.OutlookMsg }),
        ["Email tnef"] = new(() => new EmailSaveOptions { Format = EmailFileFormat.Tnef }),
        ["Email template"] = new(() => new EmailSaveOptions { Format = EmailFileFormat.OutlookTemplate }),
        ["Email raw"] = new(() => new EmailSaveOptions { PreserveRawSource = true }, () => Opened("Email")),
        ["Excel xls"] = new(() => new ExcelSaveOptions { Format = ExcelFileFormat.Xls }),
        ["Excel xlsb"] = new(() => new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb }),
        ["Excel xlsm"] = new(() => null),
        ["Excel strict"] = new(() => new ExcelSaveOptions { StrictOpenXml = true }),
        ["Excel strict encrypted"] = new(() => new ExcelSaveOptions { StrictOpenXml = true, Password = Password }),
        ["Excel encrypted"] = new(() => new ExcelSaveOptions { Password = Password }),
        ["Excel xls encrypted"] = new(() => new ExcelSaveOptions { Format = ExcelFileFormat.Xls, Password = Password }),
        ["Excel xlsb encrypted"] = new(() => new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb, Password = Password }),
        ["Excel validated"] = new(() => new ExcelSaveOptions { ValidatePackage = true }),
        ["Excel table"] = new(() => null, () => ExcelWithTable()),
        ["Excel picture"] = new(() => null, () => With((ExcelDocument)Documents["Excel"](), workbook => workbook.Sheets[0].AddImage(3, 3, Pixel))),
        ["Excel opened"] = new(() => null, () => Opened("Excel")),
        ["Excel opened encrypted"] = new(() => new ExcelSaveOptions { Password = Password }, () => Opened("Excel")),
        ["Excel properties"] = new(() => null, () => Opened("Excel", workbook => workbook.Properties.Title = "Changed")),
        ["Excel edited"] = new(() => null, () => Opened("Excel", EditWorkbook)),
        ["Excel edited strict"] = new(() => null, () => Opened("Excel", EditWorkbook, new ExcelSaveOptions { StrictOpenXml = true })),
        ["Excel xls opened"] = new(() => new ExcelSaveOptions { Format = ExcelFileFormat.Xls }, () => Opened("Excel", save: new ExcelSaveOptions { Format = ExcelFileFormat.Xls })),
        ["Excel xls edited"] = new(() => new ExcelSaveOptions { Format = ExcelFileFormat.Xls }, () => Opened("Excel", EditWorkbook, new ExcelSaveOptions { Format = ExcelFileFormat.Xls })),
        ["Excel xlsb opened"] = new(() => new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb }, () => Opened("Excel", save: new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb })),
        ["Excel xlsb edited"] = new(() => new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb }, () => Opened("Excel", EditWorkbook, new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb })),
        ["OneNote package"] = new(() => new OneNoteSaveOptions { StorageFormat = OneNoteStorageFormat.FileSynchronizationPackage }),
        ["Ods encrypted"] = new(() => new OdfSaveOptions { Encryption = new OdfEncryptionOptions { Password = Password } }),
        ["Ods 1.3"] = new(() => new OdfSaveOptions { CompatibilityProfile = OdfCompatibilityProfile.Odf13 }),
        ["Odt encrypted"] = new(() => new OdfSaveOptions { Encryption = new OdfEncryptionOptions { Password = Password } }),
        ["Odt opened"] = new(() => new OdfSaveOptions { CompatibilityProfile = OdfCompatibilityProfile.PreserveSource }, () => Opened("Odt")),
        ["Pdf encrypted"] = new(() => new PdfSaveOptions { Encryption = new PdfStandardEncryptionOptions(Password) }),
        ["Pdf lossy"] = new(() => new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }),
        ["Pdf opened"] = new(() => null, () => Opened("Pdf")),
        ["Pdf opened encrypted"] = new(() => new PdfSaveOptions { Encryption = new PdfStandardEncryptionOptions(Password) }, () => Opened("Pdf")),
        ["PowerPoint ppt"] = new(() => new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }),
        ["PowerPoint pot"] = new(() => new PowerPointSaveOptions { Format = PowerPointFileFormat.Pot }),
        ["PowerPoint pps"] = new(() => new PowerPointSaveOptions { Format = PowerPointFileFormat.Pps }),
        ["PowerPoint pptm"] = new(() => new PowerPointSaveOptions { Format = PowerPointFileFormat.Pptm }),
        ["PowerPoint encrypted"] = new(() => new PowerPointSaveOptions { Password = Password }),
        ["PowerPoint ppt encrypted"] = new(() => new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt, Password = Password }),
        ["PowerPoint opened"] = new(() => null, () => Opened("PowerPoint")),
        ["Project mpp14"] = new(() => new ProjectSaveOptions { Format = ProjectFileFormat.Mpp14, LossPolicy = OfficeLossPolicy.Report }),
        ["Project mpt12"] = new(() => new ProjectSaveOptions { Format = ProjectFileFormat.Mpt12, LossPolicy = OfficeLossPolicy.Report }),
        ["Project mpp9"] = new(() => new ProjectSaveOptions { Format = ProjectFileFormat.Mpp9, LossPolicy = OfficeLossPolicy.Report }),
        ["Project mpp8"] = new(() => new ProjectSaveOptions { Format = ProjectFileFormat.Mpp8, LossPolicy = OfficeLossPolicy.Report }),
        ["Project mpx"] = new(() => new ProjectSaveOptions { Format = ProjectFileFormat.Mpx4, LossPolicy = OfficeLossPolicy.Report }),
        ["Project opened"] = new(() => new ProjectSaveOptions { Format = ProjectFileFormat.Mpp14, LossPolicy = OfficeLossPolicy.Report }, () => Opened("Project", save: new ProjectSaveOptions { Format = ProjectFileFormat.Mpp14, LossPolicy = OfficeLossPolicy.Report })),
        ["Visio template"] = new(() => new VisioSaveOptions { PackageType = VisioPackageType.Template }),
        ["Visio opened"] = new(() => null, () => Opened("Visio")),
        ["Word doc"] = new(() => new WordSaveOptions { Format = WordFileFormat.Doc }),
        ["Word docm"] = new(() => null),
        ["Word dotx"] = new(() => null),
        ["Word encrypted"] = new(() => new WordSaveOptions { Password = Password }),
        ["Word opened"] = new(() => null, () => Opened("Word")),
        ["Word doc opened"] = new(() => new WordSaveOptions { Format = WordFileFormat.Doc }, () => Opened("Word", save: new WordSaveOptions { Format = WordFileFormat.Doc }))
    };

    private static object CreateFor(string name) =>
        Variants.TryGetValue(name, out Variant? variant) && variant.Document != null ? variant.Document() : Documents[name.Split(' ')[0]]();

    private static void AddTable(dynamic database) {
        using (database.BeginUpdate()) database.Tables.Add("Added").Columns.Add("Name", AccessDataType.ShortText);
    }

    private static void EditWorkbook(dynamic workbook) => ((ExcelDocument)workbook).Sheets[0].Cell(5, 1).Value("Added");

    private static ExcelDocument ExcelWithTable() {
        var rows = new System.Data.DataTable("Rows") { Columns = { "Reopened", "Value" } };
        for (int row = 0; row < 50; row++) rows.Rows.Add("Row " + row, "Value");
        ExcelDocument workbook = ExcelDocument.Create();
        workbook.AddSheet("Data").AddTable(rows);
        return workbook;
    }

    /// <summary>The document saved, opened again and changed.</summary>
    private static object Opened(string name, Action<dynamic>? edit = null, OfficeOutputOptions? save = null) {
        dynamic document = Documents[name]();
        try {
            var saved = new MemoryStream();
            document.Save(saved, (dynamic?)save);
            saved.Position = 0;
            System.Reflection.MethodInfo load = ((object)document).GetType().GetMethods().First(method => method is { Name: "Load", IsStatic: true, IsGenericMethod: false }
                && method.GetParameters() is { Length: > 1 } parameters && parameters[0].ParameterType == typeof(Stream) && parameters.Skip(1).All(parameter => parameter.HasDefaultValue));
            object opened = load.Invoke(null, load.GetParameters().Select((parameter, index) => index == 0 ? saved : parameter.DefaultValue).ToArray())!;
            edit?.Invoke((dynamic)opened);
            return opened;
        } finally { (document as IDisposable)?.Dispose(); }
    }

    public static IEnumerable<object[]> Cases() =>
        from document in Documents.Keys.Concat(Variants.Keys) from asynchronous in new[] { false, true } select new object[] { document, asynchronous };

    [Theory]
    [MemberData(nameof(Cases))]
    public Task ACanceledStreamSaveNeverLeavesACutOffDocument(string name, bool asynchronous) =>
        CheckEveryMoment(name + (asynchronous ? " async" : ""), (stream, token) => Save(name, stream, asynchronous, token));

    [Theory]
    [MemberData(nameof(Cases))]
    public async Task ASaveCanceledWhileItsOutputIsPreparedKeepsTheOldContent(string name, bool asynchronous) {
        byte[] old = Enumerable.Repeat((byte)0x55, 1000).ToArray();
        using var cancellation = new CancellationTokenSource();
        using var stream = new CancelingStream(old, int.MaxValue, cancellation) { CancelWhenMeasured = true };
        Exception? failure = await Record.ExceptionAsync(() => Save(name, stream, asynchronous, cancellation.Token));
        // A save that builds its output without looking at the stream finishes before the cancellation.
        if (!cancellation.IsCancellationRequested) { Assert.Null(failure); return; }
        Assert.True(failure is OperationCanceledException, $"{name} ended with {failure?.GetType().Name ?? "success"}");
        Assert.True(old.AsSpan().SequenceEqual(stream.ToArray()), name + " changed the stream");
    }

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

    // Path saves check the extension for these; the others write any file. A variant without its own entry uses its format's.
    private static readonly Dictionary<string, string> Extensions = new(StringComparer.Ordinal) {
        ["Access"] = ".accdb", ["Access mdb"] = ".mdb", ["Email"] = ".eml", ["Email msg"] = ".msg", ["Email tnef"] = ".dat",
        ["Email template"] = ".oft", ["Epub"] = ".epub", ["Excel"] = ".xlsx", ["Excel xls"] = ".xls", ["Excel xlsb"] = ".xlsb",
        ["Excel xlsm"] = ".xlsm", ["Keynote"] = ".key", ["Numbers"] = ".numbers", ["Pages"] = ".pages", ["PowerPoint"] = ".pptx", ["PowerPoint ppt"] = ".ppt",
        ["PowerPoint pot"] = ".pot", ["PowerPoint pps"] = ".pps", ["PowerPoint pptm"] = ".pptm", ["Project"] = ".xml", ["Project mpp14"] = ".mpp",
        ["Project opened"] = ".mpp", ["Project mpt12"] = ".mpt", ["Project mpp9"] = ".mpp", ["Project mpp8"] = ".mpp", ["Project mpx"] = ".mpx", ["Publisher"] = ".pub",
        ["Visio"] = ".vsdx", ["Visio template"] = ".vstx", ["Word"] = ".docx", ["Word doc"] = ".doc", ["Word docm"] = ".docm",
        ["Word dotx"] = ".dotx", ["OneNote package"] = ".one", ["OneNoteNotebook"] = ".onepkg"
    };

    internal static string ExtensionFor(string name) =>
        Extensions.Where(entry => (name + " ").StartsWith(entry.Key + " ", StringComparison.Ordinal)).OrderByDescending(entry => entry.Key.Length)
            .Select(entry => entry.Value).FirstOrDefault() ?? ".out";

    [Theory]
    [MemberData(nameof(Cases))]
    public async Task ASaveOverTheSizeLimitKeepsTheOldContent(string name, bool asynchronous) {
        using var complete = new MemoryStream();
        await Save(name, complete, asynchronous, CancellationToken.None);
        Assert.True(complete.Length > 1, name + " needs content to exceed a limit");
        OfficeOutputOptions limited = Limited(name, complete.Length / 2);

        async Task Refuse(object target, Func<byte[]> content, byte[] old, bool copy = false) {
            Exception failure = await Assert.ThrowsAnyAsync<Exception>(() => Save(name, target, asynchronous, CancellationToken.None, limited, copy));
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
            string path = Path.Combine(folder, "document" + ExtensionFor(name));
            File.WriteAllBytes(path, old);
            await Refuse(path, () => File.ReadAllBytes(path), old);
            if (Documents[name.Split(' ')[0]]().GetType().GetMethod("SaveCopy") != null) await Refuse(path, () => File.ReadAllBytes(path), old, copy: true);
            Assert.Equal(path, Assert.Single(Directory.GetFileSystemEntries(folder)));
        } finally { Directory.Delete(folder, true); }
    }

    private static OfficeOutputOptions Limited(string name, long maximumBytes) {
        OfficeOutputOptions options;
        if (Variants.TryGetValue(name, out Variant? variant) && variant.Options() is { } selected) options = selected;
        else {
            object document = CreateFor(name);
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

    internal static async Task Save(string name, dynamic target, bool asynchronous, CancellationToken token, OfficeOutputOptions? limited = null,
        bool copy = false) {
        dynamic document = CreateFor(name);
        dynamic? options = limited ?? (Variants.TryGetValue(name, out Variant? variant) ? variant.Options() : null);
        try {
            if (copy && asynchronous) await document.SaveCopyAsync(target, options, token);
            else if (copy) document.SaveCopy(target, options, token);
            else if (asynchronous) await document.SaveAsync(target, options, token);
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

        // MemoryStream reads its own length while it grows or is resized; that isn't the save measuring the old content.
        private bool _writing;

        public override bool CanSeek => !ForwardOnly;

        /// <summary>Cancels the token when the old content's length is read, which happens before the output is staged.</summary>
        public bool CancelWhenMeasured { get; init; }

        public override long Length {
            get {
                if (ForwardOnly && !_writing) throw new NotSupportedException();
                if (CancelWhenMeasured && Changes == 0 && !_writing) _cancellation?.Cancel();
                return base.Length;
            }
        }

        public override long Position {
            get => ForwardOnly && !_writing ? throw new NotSupportedException() : base.Position;
            set { if (ForwardOnly && !_writing) throw new NotSupportedException(); base.Position = value; }
        }

        public override void SetLength(long value) {
            _writing = true;
            try { base.SetLength(value); } finally { _writing = false; }
            Changed();
        }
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
