using System.Collections;
using System.Reflection;
using System.Text;
using OfficeIMO.Bibliography;
using OfficeIMO.Csv;
using OfficeIMO.Data.Conversions;
using OfficeIMO.Email;
using OfficeIMO.Epub;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Html;
using OfficeIMO.Html;
using OfficeIMO.Markdown;
using OfficeIMO.Ocr;
using OfficeIMO.OneNote;
using OfficeIMO.OneNote.Markdown;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Ocr;
using OfficeIMO.PowerPoint;
using OfficeIMO.Project;
using OfficeIMO.Provenance;
using OfficeIMO.Word;

namespace OfficeIMO.OptionsContract.Tests;

/// <summary>
/// A limit the caller can set ends in <see cref="OfficeLimitExceededException"/> with the name of the option or parameter,
/// whatever the document is used for.
/// </summary>
public sealed class LimitContractTests {
    private sealed record Limited(string Owner, string LimitName, Action Use);

    // Entry points that take no document options, so the option sweep below can't reach them.
    private static readonly Dictionary<string, Limited> Operations = new(StringComparer.Ordinal) {
        ["Excel named style"] = new(OfficeLimitOwners.Excel, "maxCells", () => WithSheet(sheet => sheet.ApplyNamedStyle("Good", "A1:B2", maxCells: 1))),
        ["Excel row insertion"] = new(OfficeLimitOwners.Excel, "MaxSnapshotCharacters",
            () => WithSheet(sheet => sheet.InsertRowsTransactional(1, options: new ExcelMutationPlanOptions { MaxSnapshotCharacters = 1 }))),
        ["Excel merged ranges"] = new(OfficeLimitOwners.Excel, "maxRanges", () => WithSheet(sheet => {
            sheet.Range("A1:B1").Merge();
            sheet.Range("A2:B2").Merge();
            sheet.GetMergedRanges(maxRanges: 1);
        })),
        ["Excel VBA project"] = new(OfficeLimitOwners.Excel, "maxBytes", () => {
            using var document = ExcelDocument.Create();
            document.SetVbaProjectBytes(new MemoryStream(new byte[2]), maxBytes: 1);
        }),
        ["Word payload"] = new(OfficeLimitOwners.Word, "maxBytes", () => {
            using var document = WordDocument.Create();
            document.ReplaceEmbeddedPayload("payload", new MemoryStream(new byte[2]), maxBytes: 1);
        }),
        ["Html site bundle"] = new(OfficeLimitOwners.Html, "MaxArchiveBytes",
            () => HtmlSiteBundle.Load(new MemoryStream(new byte[2]), new HtmlSiteBundleOptions { MaxArchiveBytes = 1 })),
        ["Page selection"] = new(OfficeLimitOwners.Office, "maxPages", () => OfficePageSelector.Parse("all").Resolve(2, 1)),
        ["Image export selection"] = new(OfficeLimitOwners.ImageExportBatch, "MaxOutputs", () => {
            using var document = ExcelDocument.Create();
            document.AddSheet("One");
            document.AddSheet("Two");
            document.ToImages(new ExcelImageExportOptions { PageSelector = OfficePageSelector.Parse("all"), MaxOutputs = 1 });
        }),
        ["Pdf form data"] = new(OfficeLimitOwners.Pdf, "maxDocumentCharacters",
            () => PdfFormDataSet.ParseXfdf("<xfdf xmlns=\"http://ns.adobe.com/xfdf/\"/>", maxDocumentCharacters: 1)),
        ["Excel HTML merged ranges"] = new(OfficeLimitOwners.Excel, "MaxMergedRangesPerSheet", () => WithSheet(sheet => {
            sheet.Range("A1:B1").Merge();
            sheet.Range("A2:B2").Merge();
            sheet.Document.ToHtml(new ExcelHtmlExportOptions { MaxMergedRangesPerSheet = 1 });
        })),
        ["OneNote content depth"] = new(OfficeLimitOwners.OneNote, "MaxContentDepth", () => {
            var parent = new OneNoteOutline();
            parent.AddChild(new OneNoteParagraph());
            var section = OneNoteSection.Create();
            section.AddPage(new OneNotePage().Outline(parent));
            section.ToMarkdown(new OneNoteMarkdownExportOptions { MaxContentDepth = 1 });
        }),
        ["Outlook message"] = new(OfficeLimitOwners.Email, "MaxCompoundDirectoryEntries", () => {
            using var message = new MemoryStream();
            using (EmailDocument document = EmailDocument.Create().Subject("Limits")) document.Save(message, new EmailSaveOptions { Format = EmailFileFormat.OutlookMsg });
            message.Position = 0;
            EmailDocument.Load(message, new EmailLoadOptions { MaxCompoundDirectoryEntries = 2 }).Dispose();
        }),
        ["Project table"] = new(OfficeLimitOwners.Project, "maxRows",
            () => _ = new ProjectDataTable(new[] { "Name" }, new[] { new[] { "One" }, new[] { "Two" } }, maxRows: 1)),
        ["Citations"] = new("bibliography", "MaxCitationItems", () => new CslProcessor(
            BibliographyDocument.Parse("@book{one, title = {One}}\n@book{two, title = {Two}}", new BibliographyLoadOptions { Format = BibliographyFormat.BibTex }),
            CslStyle.Parse("<style xmlns=\"http://purl.org/net/xbiblio/csl\" class=\"in-text\" version=\"1.0\"><citation><layout><text variable=\"title\"/></layout></citation></style>"),
            new CslRenderOptions { MaxCitationItems = 1 }).Render(new[] { Cite("one", "two") })),
        ["Data conversion"] = new("data-conversions", "MaxColumns", () => CsvDocument.Parse("A,B\n1,2\n").ToJson(new DataConversionOptions { MaxColumns = 1 })),
        ["Text integrity"] = new(OfficeLimitOwners.TextIntegrity, "MaxEncodedBytes",
            () => OfficeTextIntegrityReview.Inspect(Encoding.UTF8.GetBytes("Text"), new OfficeTextIntegrityOptions { MaxEncodedBytes = 1 })),
        ["Epub chapter"] = new(OfficeLimitOwners.Epub, "MaxEntryBytes", () => {
            using var saved = new MemoryStream();
            ((EpubPublication)SaveCancellationContractTests.Documents["Epub"]()).Save(saved);
            saved.Position = 0;
            EpubPublication.Load(saved, new EpubPublicationLoadOptions { MaxEntryBytes = 4096 })
                .AddChapter("large", "EPUB/large.xhtml", "Large", "<p>" + new string('x', 8192) + "</p>");
        })
    };

    public static TheoryData<string> OperationNames() => new(Operations.Keys);

    [Theory]
    [MemberData(nameof(OperationNames))]
    public void AnOperationOverItsLimitNamesTheLimit(string name) {
        Limited operation = Operations[name];
        OfficeLimitExceededException failure = Assert.IsType<OfficeLimitExceededException>(Record.Exception(operation.Use));
        Assert.Equal((operation.Owner, operation.LimitName), (failure.Owner, failure.LimitName));
    }

    public static TheoryData<string> DocumentNames() => new(SaveCancellationContractTests.Documents.Keys);

    /// <summary>Limits that only a binary file reaches, so the sweep over the default formats can't.</summary>
    [Theory]
    [InlineData("doc", nameof(WordLoadOptions.MaxLegacyInputBytes), 600)]
    [InlineData("doc", nameof(WordLoadOptions.MaxDecodedCharacters), 4)]
    [InlineData("xls", nameof(ExcelLoadOptions.MaxLegacyInputBytes), 600)]
    [InlineData("xlsb", nameof(ExcelLoadOptions.MaxStringCharacters), 4)]
    [InlineData("ppt", nameof(PowerPointLoadOptions.MaxLegacyInputBytes), 600)]
    [InlineData("ppt", nameof(PowerPointLoadOptions.MaxRecordCount), 3)]
    public async Task LimitsOfBinaryFormatsNameTheOption(string format, string limitName, int limit) {
        (byte[] content, Type optionsType) = BinaryFile(format);
        object options = Activator.CreateInstance(optionsType)!;
        optionsType.GetProperty(limitName)!.SetValue(options, limit);
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + "." + format);
        try {
            File.WriteAllBytes(path, content);
            foreach (Func<Task<IDisposable>> load in new Func<Task<IDisposable>>[] {
                () => Task.FromResult(Load(path, null, options)), () => Task.FromResult(Load(null, new MemoryStream(content), options)),
                () => LoadAsync(new MemoryStream(content), options)
            }) {
                OfficeLimitExceededException error = await Assert.ThrowsAsync<OfficeLimitExceededException>(async () => (await load()).Dispose());
                Assert.Equal((limitName, (long?)limit), (error.LimitName, error.Limit));
            }
        } finally { File.Delete(path); }
    }

    private static (byte[] Content, Type Options) BinaryFile(string format) {
        switch (format) {
            case "doc":
                using (var document = WordDocument.Create()) {
                    document.AddParagraph("A paragraph of text");
                    return (document.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc }), typeof(WordLoadOptions));
                }
            case "ppt":
                using (var document = PowerPointDocument.Create()) {
                    document.AddSlide();
                    return (document.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }), typeof(PowerPointLoadOptions));
                }
            default:
                using (var document = ExcelDocument.Create()) {
                    document.AddSheet("Data").Cell(1, 1).Value("A cell with text");
                    ExcelSaveOptions saving = format == "xls" ? new ExcelSaveOptions { Format = ExcelFileFormat.Xls }
                        : new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb, XlsbUseSharedStrings = false };
                    return (document.ToBytes(saving), typeof(ExcelLoadOptions));
                }
        }
    }

    private static IDisposable Load(string? path, Stream? stream, object options) => options switch {
        WordLoadOptions word => path != null ? WordDocument.Load(path, word) : WordDocument.Load(stream!, word),
        ExcelLoadOptions excel => path != null ? ExcelDocument.Load(path, excel) : ExcelDocument.Load(stream!, excel),
        _ => path != null ? PowerPointDocument.Load(path, (PowerPointLoadOptions)options) : PowerPointDocument.Load(stream!, (PowerPointLoadOptions)options)
    };

    private static async Task<IDisposable> LoadAsync(Stream stream, object options) => options switch {
        WordLoadOptions word => await WordDocument.LoadAsync(stream, word),
        ExcelLoadOptions excel => await ExcelDocument.LoadAsync(stream, excel),
        _ => await PowerPointDocument.LoadAsync(stream, (PowerPointLoadOptions)options)
    };

    [Theory]
    [MemberData(nameof(DocumentNames))]
    public void EveryLimitOfLoadAndSaveOptionsFailsTheSameWay(string name) {
        object document = SaveCancellationContractTests.Documents[name]();
        try {
            using var saved = new MemoryStream();
            ((dynamic)document).Save(saved);
            byte[] content = saved.ToArray();
            IEnumerable<MethodInfo> entryPoints = document.GetType().GetMethods().Where(method => !method.IsGenericMethod
                && (method is { Name: "Load", IsStatic: true } or { Name: "Save", IsStatic: false }) && TakesStreamAndOptions(method.GetParameters(), 0));
            var failures = new List<string>();
            foreach (MethodInfo method in entryPoints) Check(method, name, failures, arguments => {
                using var stream = new MemoryStream();
                if (method.IsStatic) stream.Write(content, 0, content.Length);
                stream.Position = 0;
                arguments[0] = stream;
                object? result = method.Invoke(method.IsStatic ? null : document, BindingFlags.DoNotWrapExceptions, null, arguments, null);
                (result as IDisposable)?.Dispose();
            });
            Assert.True(failures.Count == 0, string.Join(Environment.NewLine, failures));
        } finally { (document as IDisposable)?.Dispose(); }
    }

    public static IEnumerable<object[]> Conversions() => SaveCancellationContractTests.Conversions()
        .Where(conversion => TakesStreamAndOptions(((MethodInfo)conversion[2]).GetParameters(), 1));

    [Theory]
    [MemberData(nameof(Conversions))]
    public void EveryLimitOfConversionOptionsFailsTheSameWay(string name, string conversion, MethodInfo method) {
        var failures = new List<string>();
        if (method.ReturnType.IsAssignableTo(typeof(Task))) return;
        Check(method, name + " " + conversion, failures, arguments => {
            object document = SaveCancellationContractTests.Documents[name]();
            using var stream = new MemoryStream();
            (arguments[0], arguments[1]) = (document, stream);
            try { method.Invoke(null, BindingFlags.DoNotWrapExceptions, null, arguments, null); } finally { (document as IDisposable)?.Dispose(); }
        });
        Assert.True(failures.Count == 0, string.Join(Environment.NewLine, failures));
    }

    [Fact]
    public void EveryLimitOfPdfReadingNamesTheOption() {
        byte[] pdf = PdfWithText();
        var failures = new List<string>();
        HashSet<string> reached = Check(typeof(PdfLoadOptions), "Pdf read", failures, options => {
            using PdfDocument document = PdfDocument.Load(new MemoryStream(pdf), (PdfLoadOptions)options);
            document.Read();
            document.ToImages();
        });
        reached.UnionWith(Check(typeof(PdfImageExportOptions), "Pdf render", failures, options => {
            using PdfDocument document = PdfDocument.Load(new MemoryStream(pdf));
            document.ToImages((PdfImageExportOptions)options);
        }));
        Assert.True(failures.Count == 0, string.Join(Environment.NewLine, failures));
        Assert.Superset(new HashSet<string> {
            nameof(PdfLoadOptions.MaxInputBytes), nameof(PdfReadLimits.MaxDecodedStreamBytes), nameof(PdfReadLimits.MaxContentOperations),
            nameof(PdfUnderstandingPipelineOptions.MaxWordsPerPage), nameof(PdfUnderstandingPipelineOptions.MaxDocumentWorkUnits),
            nameof(PdfImageExportOptions.MaxOutputBytesPerPage)
        }, reached);
    }

    [Fact]
    public void EveryLimitOfPdfOcrNamesTheOption() {
        byte[] pdf = PdfWithText();
        var failures = new List<string>();
        HashSet<string> reached = Check(typeof(PdfOcrMergeOptions), "Pdf OCR", failures, options => {
            using PdfDocument document = PdfDocument.Load(new MemoryStream(pdf));
            document.ReadWithOcrAsync(new TwoWordEngine(), (PdfOcrMergeOptions)options).GetAwaiter().GetResult();
        });
        Assert.True(failures.Count == 0, string.Join(Environment.NewLine, failures));
        Assert.Superset(new HashSet<string> {
            nameof(PdfOcrMergeOptions.MaxOcrWordsPerPage), nameof(PdfOcrMergeOptions.MaxOcrTextCharactersPerPage),
            nameof(PdfOcrMergeOptions.MaxOcrHierarchyCharactersPerPage), nameof(PdfOcrMergeOptions.MaxDiagnosticsPerPage),
            nameof(PdfOcrMergeOptions.MaxDiagnosticCharactersPerPage), nameof(PdfOcrMergeOptions.MaxProviderMetadataCharactersPerPage),
            nameof(PdfOcrMergeOptions.MaxNativeTextBlocksPerPage), nameof(PdfOcrMergeOptions.MaxNativeTextCharactersPerPage),
            nameof(PdfOcrMergeOptions.MaxRenderedBytesPerPage)
        }, reached);
    }

    private static byte[] PdfWithText() {
        using PdfDocument document = PdfDocument.Create();
        document.Content.Table(new[] { new[] { "Name", "Value" }, new[] { "First", "1" }, new[] { "Second", "2" } });
        return document.ToBytes();
    }

    private sealed class TwoWordEngine : IOcrEngine {
        public string Id => "two-words";
        public OcrEngineCapabilities Capabilities { get; } = new() { SupportedMediaTypes = new[] { "image/png" } };
        public Task<OcrResult> RecognizeAsync(OcrRequest request, CancellationToken cancellationToken = default) => Task.FromResult(new OcrResult {
            Spans = new[] { Word("Scanned", 10), Word("words", 200) },
            Diagnostics = new[] { new OcrDiagnostic { Code = "a", Message = "First finding" }, new OcrDiagnostic { Code = "b", Message = "Second finding" } },
            Provider = "provider", Model = "model", Language = "en"
        });
        private static OcrTextSpan Word(string text, double x) => new() {
            Level = OcrTextSpanLevel.Word, Text = text, Confidence = 1, CoordinateUnit = OcrCoordinateUnit.Pixels,
            BlockId = "block", ParagraphId = "paragraph", LineId = "line",
            Region = new OcrRegion { X = x, Y = 700, Width = 60, Height = 12 }
        };
    }

    private static bool TakesStreamAndOptions(ParameterInfo[] parameters, int stream) =>
        parameters.Length > stream + 1 && parameters[stream].ParameterType == typeof(Stream) && CanCreate(parameters[stream + 1].ParameterType)
        && Limits(parameters[stream + 1].ParameterType).Any() && parameters.Skip(stream + 2).All(parameter => parameter.HasDefaultValue);

    private static bool CanCreate(Type type) => type is { IsClass: true, IsAbstract: false } && type.Namespace?.StartsWith("OfficeIMO", StringComparison.Ordinal) == true
        && type.GetConstructor(Type.EmptyTypes) != null;

    /// <summary>The limits of the options, and those of the options they hold.</summary>
    private static IEnumerable<PropertyInfo[]> Limits(Type type, int depth = 0) {
        foreach (PropertyInfo property in type.GetProperties().Where(property => property.GetIndexParameters().Length == 0)) {
            Type value = Nullable.GetUnderlyingType(property.PropertyType) ?? property.PropertyType;
            if (property.Name.StartsWith("Max", StringComparison.Ordinal) && property.SetMethod is { IsPublic: true } && (value == typeof(int) || value == typeof(long)))
                yield return new[] { property };
            else if (depth < 2 && CanCreate(value) && (property.SetMethod is { IsPublic: true } || property.GetMethod is { IsPublic: true }) && !value.IsAssignableTo(typeof(IEnumerable)))
                foreach (PropertyInfo[] nested in Limits(value, depth + 1)) yield return nested.Prepend(property).ToArray();
        }
    }

    private static void Check(MethodInfo method, string name, List<string> failures, Action<object?[]> use) {
        ParameterInfo[] parameters = method.GetParameters();
        int position = Array.FindIndex(parameters, parameter => parameter.ParameterType == typeof(Stream)) + 1;
        Check(parameters[position].ParameterType, name + " " + method.Name, failures, options => {
            object?[] arguments = parameters.Select(parameter => parameter.DefaultValue).ToArray();
            arguments[position] = options;
            use(arguments);
        });
    }

    /// <summary>Sets each limit to one in turn and returns the names of those that stopped the work.</summary>
    private static HashSet<string> Check(Type optionsType, string name, List<string> failures, Action<object> use) {
        var reached = new HashSet<string>(StringComparer.Ordinal);
        foreach (PropertyInfo[] path in Limits(optionsType)) {
            object options = Activator.CreateInstance(optionsType)!, holder = options;
            PropertyInfo limit = path[^1];
            Exception? failure = Record.Exception(() => {
                foreach (PropertyInfo step in path[..^1]) {
                    object? next = step.GetValue(holder);
                    if (next == null) {
                        if (step.SetMethod is not { IsPublic: true }) return;
                        step.SetValue(holder, next = Activator.CreateInstance(step.PropertyType));
                    }
                    holder = next!;
                }
                limit.SetValue(holder, Convert.ChangeType(1, Nullable.GetUnderlyingType(limit.PropertyType) ?? limit.PropertyType), BindingFlags.DoNotWrapExceptions, null, null, null);
                use(options);
            });
            // One can be below the smallest value an option accepts, or enough for a small document.
            if (failure is null or ArgumentException) continue;
            // A conversion that already has a report throws it with the limit inside.
            if (failure is OfficeConversionException { InnerException: OfficeLimitExceededException inner }) failure = inner;
            if (failure is OfficeLimitExceededException exceeded && exceeded.LimitName == limit.Name) {
                reached.Add(limit.Name);
                continue;
            }
            failures.Add($"{name} {string.Join(".", path.Select(step => step.Name))}: {failure.GetType().Name} "
                + $"{(failure as OfficeLimitExceededException)?.LimitName} {failure.Message.Split('\n')[0]}");
        }
        return reached;
    }

    private static CslCitation Cite(params string[] keys) {
        var citation = new CslCitation("cluster");
        foreach (string key in keys) citation.AddItem(new CslCitationItem(key));
        return citation;
    }

    private static void WithSheet(Action<ExcelSheet> use) {
        using ExcelDocument workbook = ExcelDocument.Create();
        ExcelSheet sheet = workbook.AddSheet("Data");
        sheet.Cell(1, 1).Value("One");
        use(sheet);
    }
}
