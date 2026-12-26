using System.Reflection;
using System.Runtime.CompilerServices;

namespace OfficeIMO.OptionsContract.Tests;

/// <summary>Checks the operations that callers share across document engines and conversion packages.</summary>
public sealed class CrossFormatContractTests {
    [Fact]
    public void DocumentFactoriesAndAsyncReadersSupportTheCommonLifetime() {
        var failures = new List<string>();
        var readers = OptionsContractTests.PublicMethods()
            .Where(m => m.Name == "Load" && m.IsStatic && m.ReturnType == m.DeclaringType
                && m.ReturnType.Name.EndsWith("Document", StringComparison.Ordinal))
            .Select(m => m.ReturnType);
        foreach (Type document in SaveContractTests.DocumentTypes().Union(readers)) {
            if (!typeof(IDisposable).IsAssignableFrom(document)) failures.Add($"{document} cannot be used with using");
            if (document.GetConstructors().Length != 0) failures.Add($"{document} exposes a constructor outside its factories");

            MethodInfo[] methods = document.GetMethods(BindingFlags.Public | BindingFlags.Static | BindingFlags.DeclaredOnly);
            foreach (MethodInfo load in methods.Where(m => m.Name == "Load")) {
                Type[] signature = load.GetParameters().Select(p => p.ParameterType).ToArray();
                if (signature[0] != typeof(string) && signature[0] != typeof(Stream)) continue;
                MethodInfo? asyncLoad = methods.SingleOrDefault(m => m.Name == "LoadAsync"
                    && m.GetParameters().Select(p => p.ParameterType).SequenceEqual(signature));
                if (asyncLoad?.ReturnType != typeof(Task<>).MakeGenericType(document))
                    failures.Add($"{document}.Load({signature[0].Name}) needs a matching LoadAsync");
            }
        }
        Check(failures);
    }

    [Fact]
    public void PathFactoriesAlsoOfferACallerOwnedStreamWithTheSameOptions() {
        var documents = SaveContractTests.DocumentTypes();
        var factories = OptionsContractTests.ShippedTypes().Where(type => documents.Any(owner => owner.IsAssignableFrom(type)))
            .SelectMany(type => type.GetMethods(BindingFlags.Public | BindingFlags.Static | BindingFlags.DeclaredOnly))
            .Where(method => method.Name == "Create" && method.ReturnType == method.DeclaringType).ToArray();
        foreach (MethodInfo path in factories.Where(method => method.GetParameters() is [{ ParameterType: var first, Name: "path" }, ..]
            && first == typeof(string))) {
            var parameters = path.GetParameters();
            var signature = parameters.Select(p => p.ParameterType).ToArray();
            signature[0] = typeof(Stream);
            MethodInfo? factory = path.DeclaringType!.GetMethod("Create", signature);
            Assert.True(factory?.ReturnType == path.ReturnType, $"{path.DeclaringType} needs a matching stream factory");
            // A scoped factory requires a callback. Exercise the underlying destination here once per format.
            if (parameters.Skip(1).Any(p => !p.IsOptional)) continue;
            using var stream = new MemoryStream();
            byte[] previous = new byte[128 * 1024];
            stream.Write(previous);
            var arguments = parameters.Select(p => p.DefaultValue).ToArray();
            arguments[0] = stream;
            using (var document = (IDisposable)factory!.Invoke(null, arguments)!) {
                // Each native iWork package requires at least one piece of content.
                switch (document) {
                    case IWork.IWorkKeynoteDocument keynote: keynote.AddSlide(); break;
                    case IWork.IWorkPagesDocument pages: pages.AddParagraph("Receipt"); break;
                    case IWork.IWorkNumbersDocument numbers:
                        numbers.AddSheet("Data").AddTable(IWork.IWorkTableData.Create(1, 1).SetText(1, 1, "Value"));
                        break;
                }
                MethodInfo save = document.GetType().GetMethods().Single(m => m.Name == "Save" && m.GetParameters().All(p => p.IsOptional));
                save.Invoke(document, save.GetParameters().Select(p => Type.Missing).ToArray());
                Assert.True(stream.Length < previous.Length, $"{path.ReturnType} did not replace the previous contents");
                Assert.True(stream.CanWrite);
            }
            Assert.True(stream.CanWrite);
        }
    }

    // Anchor the supported model + writer families independently of reflection. Losing an entire
    // family, or both async members at once, must still fail the contract.
    private static readonly Dictionary<Type, string[]> PairedRoutes = new() {
        [typeof(AsciiDoc.AsciiDocDocument)] = ["Markdown", "Pdf"],
        [typeof(Chm.ChmDocument)] = ["Epub", "Markdown", "Pdf"],
        [typeof(Csv.CsvDocument)] = ["Excel"],
        [typeof(DjVu.DjVuDocument)] = ["Images", "Pdf"],
        [typeof(Email.EmailDocument)] = ["Html", "Image", "Images", "Pdf"],
        [typeof(Epub.EpubDocument)] = ["Images"],
        [typeof(Excel.ExcelChart)] = ["Image"],
        [typeof(Excel.ExcelDocument)] = ["Html", "Images", "Ods", "Pdf"],
        [typeof(Excel.ExcelRange)] = ["Image"],
        [typeof(Excel.ExcelSheet)] = ["Csv", "Html", "Image", "Images"],
        [typeof(Html.HtmlConversionDocument)] = ["Epub", "Excel", "Image", "Images", "Markdown", "Pdf", "PowerPoint", "Rtf", "Word"],
        [typeof(IWork.IWorkDocument)] = ["Excel", "PowerPoint", "Word"],
        [typeof(Invoicing.Pdf.PdfInvoiceDocument)] = ["Pdf"],
        [typeof(Jupyter.JupyterDocument)] = ["Html", "Markdown", "Pdf", "PowerShell", "Word"],
        [typeof(Latex.LatexDocument)] = ["Markdown", "Pdf"],
        [typeof(Markdown.MarkdownDocument)] = ["AsciiDoc", "Html", "Latex", "Pdf", "PowerPoint", "Rtf", "Word"],
        [typeof(Markup.OfficeMarkupDocument)] = ["PowerPoint"],
        [typeof(Mhtml.MhtmlDocument)] = ["Images", "Pdf"],
        [typeof(OneNote.OneNoteNotebook)] = ["Html", "Images", "Markdown", "Pdf"],
        [typeof(OneNote.OneNotePage)] = ["Image"],
        [typeof(OneNote.OneNoteSection)] = ["Html", "Images", "Markdown", "Pdf"],
        [typeof(OpenDocument.OdgDocument)] = ["Images", "Pdf"],
        [typeof(OpenDocument.OdpDocument)] = ["Images", "Pdf", "PowerPoint"],
        [typeof(OpenDocument.OdsDocument)] = ["Excel", "Images", "Pdf"],
        [typeof(OpenDocument.OdtDocument)] = ["Images", "Pdf", "Word"],
        [typeof(Pdf.Ocr.PdfOcrMergeResult)] = ["Excel", "Html", "PowerPoint", "Word"],
        [typeof(Pdf.PdfDocument)] = ["Excel", "Html", "Images", "Odp", "Ods", "Odt", "PdfA", "PowerPoint", "Rtf", "Word"],
        [typeof(PowerPoint.PowerPointDocument)] = ["Html", "Images", "Odp", "Pdf"],
        [typeof(PowerPoint.PowerPointSlide)] = ["Image"],
        [typeof(Project.ProjectDataExportResult)] = ["Excel"],
        [typeof(Project.ProjectView)] = ["Excel", "Html", "Images", "Pdf", "PowerPoint", "Word"],
        [typeof(Publisher.PublisherDocument)] = ["Images", "Pdf"],
        [typeof(Reader.OfficeDocumentReadResult)] = ["Pdf"],
        [typeof(Reporting.ReportDocument)] = ["Images"],
        [typeof(Rtf.RtfDocument)] = ["Html", "Images", "Markdown", "Pdf", "Word"],
        [typeof(Visio.VisioDocument)] = ["Image", "Images", "Pdf"],
        [typeof(Visio.VisioPage)] = ["Image"],
        [typeof(Word.WordDocument)] = ["Html", "Image", "Images", "Markdown", "Odt", "Pdf", "Rtf"],
        [typeof(Xps.XpsDocument)] = ["Images", "Pdf"],
        [typeof(IEnumerable<Access.AccessReportPage>)] = ["Html", "Images", "Pdf"],
        [typeof(IEnumerable<Pdf.PdfImageDocumentSource>)] = ["Pdf"],
        [typeof(IEnumerable<string>)] = ["Pdf"],
    };

    // Exports that write a folder, or commit a store through a staged file next to the destination. A stream overload can be
    // added later without changing the path form.
    private static readonly HashSet<(Type, string)> PathOnly = [
        (typeof(Email.Store.EmailStore), "MaildirTree"),
        (typeof(Email.Store.EmailStore), "MailDirectory"),
        (typeof(Email.Store.EmailStore), "Mbox"),
        (typeof(Email.Store.EmailStore), "MboxTree"),
        (typeof(Email.Store.EmailStore), "Messages"),
        (typeof(Email.Store.EmailStore), "Pst"),
        (typeof(Email.Store.EmailStore), "ZimbraArchive"),
    ];

    // These exports have no editable model conversion.
    private static readonly Dictionary<Type, string[]> WriterOnly = new() {
        [typeof(Access.AccessTable)] = ["Csv", "Excel"],
        [typeof(Comic.ComicDocument)] = ["Cbz"],
        [typeof(Email.Store.EmailStore)] = ["MaildirTree", "MailDirectory", "Mbox", "MboxTree", "Messages", "Pst", "ZimbraArchive"],
        [typeof(Epub.EpubDocument)] = ["Azw3"],
        [typeof(Jupyter.JupyterOutput)] = ["Csv", "Excel"],
        [typeof(Reporting.ReportDocument)] = ["Csv", "Excel", "Html", "Json", "Pdf", "Rdl", "Rtf", "Word", "Xml"],
        [typeof(Reporting.ReportInventory)] = ["Html", "Json"],
        [typeof(System.Text.Json.Nodes.JsonNode)] = ["JsonLines"],
    };

    [Fact]
    public void ConversionWritersAndModelsShareTheirDestinationAndReportContracts() {
        var calls = OptionsContractTests.PublicMethods()
            .Where(m => !m.IsStatic || m.IsDefined(typeof(ExtensionAttribute), false))
            .Where(m => m.Name.StartsWith("To", StringComparison.Ordinal) || m.Name.StartsWith("SaveAs", StringComparison.Ordinal))
            .ToLookup(m => m.IsStatic ? m.GetParameters()[0].ParameterType : m.DeclaringType!);
        var failures = new List<string>();
        foreach (Type source in calls.Select(group => group.Key).Union(PairedRoutes.Keys)) {
            var methods = calls[source].ToLookup(m => m.Name);
            string[] paired = PairedRoutes.GetValueOrDefault(source) ?? [];
            string[] writerOnly = WriterOnly.GetValueOrDefault(source) ?? [];
            foreach (string target in methods.Select(g => g.Key)
                .Where(name => name.StartsWith("SaveAs", StringComparison.Ordinal) && name.Length > 6 && char.IsUpper(name[6]))
                .Select(name => name.EndsWith("Async", StringComparison.Ordinal) ? name[6..^5] : name[6..]).Union(paired)) {
                string route = $"{source.Name} to {target}";
                foreach (string suffix in new[] { "", "Async" }) {
                    bool async = suffix.Length != 0;
                    MethodInfo[] writers = methods["SaveAs" + target + suffix].ToArray();
                    MethodInfo[] models = methods["To" + target + suffix].ToArray();
                    if (async && !paired.Contains(target) && writers.Length == 0 && models.Length == 0) continue;
                    if (writers.Length == 0) failures.Add($"{route} needs SaveAs{target}{suffix}");
                    if (models.Length != (writerOnly.Contains(target) ? 0 : 1))
                        failures.Add($"{route} has an unexpected number of To{target}{suffix} overloads");
                    var destinations = new HashSet<Type>();
                    foreach (MethodInfo writer in writers) {
                        ParameterInfo[] args = Arguments(writer);
                        if (!destinations.Add(args[0].ParameterType) || args[^1].ParameterType != typeof(CancellationToken)
                            || !typeof(OfficeConversionReport).IsAssignableFrom(ResultType(writer, async)))
                            failures.Add(OptionsContractTests.Describe(writer));
                    }
                    Type[] expected = target == "Images" || PathOnly.Contains((source, target)) ? [typeof(string)] : [typeof(string), typeof(Stream)];
                    if (!destinations.SetEquals(expected)) failures.Add($"{route} has inconsistent {suffix} save destinations");
                    foreach (MethodInfo model in models) {
                        Type result = ResultType(model, async);
                        if (async && (Payload(result) is not Type payload || methods["To" + target].FirstOrDefault()?.ReturnType != payload))
                            failures.Add($"{route} needs the same model inside the async conversion result");
                        if (writers.Any(writer => !Arguments(writer).Skip(1).Select(a => a.ParameterType)
                            .SequenceEqual(Arguments(model).Select(a => a.ParameterType))))
                            failures.Add($"{route} needs the same options and cancellation token on model and writer");
                    }
                }
            }
        }
        Check(failures);
    }

    [Fact]
    public void SharedFormattingEnumsAreReusedAcrossFormats() {
        Type[] shared = [
            typeof(OfficeAlignment), typeof(OfficeHorizontalAlignment), typeof(OfficeTabAlignment),
            typeof(OfficeTextBaseline), typeof(OfficeLineSpacingRule), typeof(OfficeConversionProfile),
            typeof(OfficeCapitalization), typeof(OfficeSectionVerticalAlignment), typeof(Markdown.MarkdownProfile),
            typeof(OneNote.OneNoteProjectionMode), typeof(Word.WordHorizontalPlacement)
        ];
        var failures = new List<string>();
        foreach (Type candidate in OptionsContractTests.ShippedTypes().Where(t => t.IsEnum && !shared.Contains(t))) {
            if (!(candidate.Name.EndsWith("Alignment", StringComparison.Ordinal)
                || candidate.Name.EndsWith("Placement", StringComparison.Ordinal)
                || candidate.Name.EndsWith("Baseline", StringComparison.Ordinal)
                || candidate.Name.EndsWith("SpacingRule", StringComparison.Ordinal)
                || candidate.Name.EndsWith("Capitalization", StringComparison.Ordinal)
                || candidate.Name.EndsWith("ProjectionMode", StringComparison.Ordinal)
                || candidate.Name.EndsWith("Profile", StringComparison.Ordinal))) continue;

            // Formats with additional native choices need a separate type to round-trip those values.
            var choices = Enum.GetNames(candidate).ToHashSet(StringComparer.Ordinal);
            foreach (Type common in shared) {
                if (choices.SetEquals(Enum.GetNames(common))) failures.Add($"{candidate} duplicates {common}");
            }
        }
        Check(failures);
    }

    [Fact]
    public void SharedFormattingUsesOneVocabularyAndUnambiguousEnumValues() {
        var failures = new List<string>();
        foreach (Type type in OptionsContractTests.ShippedTypes()) {
            if (type.IsEnum && Enum.GetValues(type).Cast<object>().Distinct().Count() != Enum.GetNames(type).Length)
                failures.Add($"{type} has multiple names for an enum value");
            // Fluent builders set a property. A selection command, such as aligning Visio shapes, is a verb.
            if (type.Name.EndsWith("Builder", StringComparison.Ordinal)) {
                foreach (MethodInfo method in type.GetMethods(BindingFlags.Public | BindingFlags.Instance | BindingFlags.DeclaredOnly)) {
                    if (method.ReturnType == type && method.Name.EndsWith("Align", StringComparison.Ordinal))
                        failures.Add($"{type}.{method.Name} should use Alignment or ColumnAlignments");
                }
            }
            foreach (PropertyInfo member in type.GetProperties(BindingFlags.Public | BindingFlags.Instance | BindingFlags.DeclaredOnly)) {
                Type value = Nullable.GetUnderlyingType(member.PropertyType) ?? member.PropertyType;
                if (member.SetMethod?.IsPublic == true && value == typeof(OfficePageSelector) && member.Name == "Pages")
                    failures.Add($"{type}.{member.Name} should distinguish PageSelector from the page collection");
                if (member.SetMethod?.IsPublic == true && member.Name.EndsWith("Inches", StringComparison.Ordinal))
                    failures.Add($"{type}.{member.Name} should use OfficeLength without a fixed unit");
                if (value == typeof(OfficeTextDecorationStyle) && member.Name is "Underline" or "Strikethrough")
                    failures.Add($"{type}.{member.Name} should distinguish {member.Name}Style from the boolean toggle");
                if (value == typeof(OfficeTextBaseline) && member.Name != "Baseline")
                    failures.Add($"{type}.{member.Name} should expose Baseline");
                if (value.IsEnum && value.Name.EndsWith("Alignment", StringComparison.Ordinal)
                    && member.Name.EndsWith("Align", StringComparison.Ordinal))
                    failures.Add($"{type}.{member.Name} should use the Alignment suffix");
                if (member.Name == "LineSpacing" && type.Name.Contains("Paragraph", StringComparison.Ordinal)
                    && value != typeof(OfficeLineSpacing)
                    // RTF has an explicit automatic rule. The legacy Word reader exposes a physical measurement only.
                    && value != typeof(Rtf.RtfLineSpacing) && value != typeof(OfficeLength))
                    failures.Add($"{type}.{member.Name} has a format-specific spacing type");
                if (type.Name.Contains("Paragraph", StringComparison.Ordinal) && value == typeof(OfficeLength)
                    && member.Name is "SpaceBefore" or "SpaceAfter")
                    failures.Add($"{type}.{member.Name} should use SpacingBefore or SpacingAfter");
            }
        }
        Check(failures);
    }

    private static ParameterInfo[] Arguments(MethodInfo method) =>
        method.IsStatic ? method.GetParameters()[1..] : method.GetParameters();

    private static Type ResultType(MethodInfo method, bool async) {
        Type result = method.ReturnType;
        if (!async) return result;
        return result.IsGenericType && result.GetGenericTypeDefinition() == typeof(Task<>)
            ? result.GetGenericArguments()[0] : typeof(void);
    }

    private static Type? Payload(Type? type) {
        for (; type != null; type = type.BaseType)
            if (type.IsGenericType && type.GetGenericTypeDefinition() == typeof(OfficeConversionResult<>)) return type.GetGenericArguments()[0];
        return null;
    }

    private static void Check(List<string> failures) =>
        Assert.True(failures.Count == 0, string.Join(Environment.NewLine, failures));
}
