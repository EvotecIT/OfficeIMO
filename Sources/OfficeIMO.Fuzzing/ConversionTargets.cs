using OfficeIMO.Chm.Tests;
using OfficeIMO.Epub;
using OfficeIMO.Epub.Image;
using OfficeIMO.Excel;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Mhtml;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.Rtf;
using OfficeIMO.Rtf.Pdf;
using OfficeIMO.Visio;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using OfficeIMO.Workflows;

namespace OfficeIMO.Fuzzing;

/// <summary>
/// Conversions of files that can be read. Every input goes through each output of its format, so a defect in a writer or
/// a layout engine shows up even when the reader accepts the file.
/// </summary>
internal static class ConversionTargets {
    private static readonly Lazy<bool> Registered = new(() => {
        OfficeWorkflow.RegisterConversions();
        return true;
    });

    public static IReadOnlyList<FuzzTarget> All { get; } = [
        Convert("docx", 128 * 1024, [".docx", ".docm"], [".pdf", ".html", ".md", ".rtf", ".odt", ".epub"], bytes => {
            using WordDocument document = WordDocument.Load(new MemoryStream(bytes));
            _ = document.ToImages().Count;
        }),
        Convert("xlsx", 128 * 1024, [".xlsx", ".xlsm"], [".pdf", ".html", ".csv", ".ods"], bytes => {
            using ExcelDocument document = ExcelDocument.Load(new MemoryStream(bytes));
            _ = document.ToImages().Count;
        }),
        Convert("pptx", 256 * 1024, [".pptx", ".pptm"], [".pdf", ".html", ".odp"], bytes => {
            using PowerPointDocument document = PowerPointDocument.Load(new MemoryStream(bytes));
            _ = document.ToImages().Count;
        }),
        Convert("doc", 512 * 1024, [".doc"], [".pdf", ".docx"]),
        Convert("xls", 512 * 1024, [".xls"], [".pdf", ".xlsx"]),
        Convert("ppt", 512 * 1024, [".ppt"], [".pdf", ".pptx"]),
        Convert("pdf", 128 * 1024, [".pdf"], [".docx", ".xlsx", ".pptx", ".html", ".md", ".rtf", ".epub"], bytes => {
            PdfDocument document = PdfDocument.Load(bytes);
            _ = document.ToImages().Count;
        }),
        Convert("rtf", 128 * 1024, [".rtf"], [".pdf", ".html", ".md", ".docx", ".epub"], bytes => _ = RtfDocument.Load(bytes).ToImages().Count),
        Convert("html", 64 * 1024, [".html", ".htm"], [".pdf", ".md", ".docx", ".rtf", ".epub"],
            bytes => _ = HtmlConversionDocument.Parse(FuzzTargets.Text(bytes)).ToImages().Count),
        Convert("markdown", 32 * 1024, [".md"], [".pdf", ".html", ".docx", ".pptx", ".rtf", ".adoc", ".tex", ".epub"]),
        Convert("odt", 128 * 1024, [".odt"], [".pdf", ".docx", ".epub"]),
        Convert("ods", 128 * 1024, [".ods"], [".pdf", ".xlsx"]),
        Convert("odp", 128 * 1024, [".odp"], [".pdf", ".pptx"]),
        Convert("epub", 256 * 1024, [".epub"], [".pdf", ".html", ".docx", ".azw3"], bytes => {
            // Exporting an empty document is refused on purpose.
            EpubDocument document = EpubDocument.Load(new MemoryStream(bytes));
            if (document.Chapters.Count != 0) _ = document.ToImages().Count;
        })
            with { GenerateSeeds = SeedGenerator.Epub },
        Convert("eml", 128 * 1024, [".eml"], [".pdf"]),
        Convert("msg", 128 * 1024, [".msg"], [".pdf", ".eml"]) with { GenerateSeeds = SeedGenerator.Msg },
        Convert("one", 1024 * 1024, [".one"], [".pdf", ".html", ".md"]),
        Convert("vsdx", 512 * 1024, [".vsdx"], [".pdf"], bytes => {
            using VisioDocument document = VisioDocument.Load(new MemoryStream(bytes));
            if (document.Pages.Count != 0) _ = document.ToImages().Count;
        }),
        Convert("ipynb", 128 * 1024, [".ipynb"], [".pdf", ".html", ".md", ".docx"]),
        Convert("adoc", 64 * 1024, [".adoc"], [".pdf", ".md"]) with { GenerateSeeds = SeedGenerator.AsciiDoc },
        Convert("tex", 64 * 1024, [".tex"], [".pdf", ".md"]),
        Convert("xps", 256 * 1024, [".xps", ".oxps"], [".pdf"]),
        Convert("djvu", 256 * 1024, [".djvu"], [".pdf"]),
        Convert("mobi", 256 * 1024, [".mobi"], [".pdf", ".html", ".md", ".epub"]),
        Convert("fb2", 256 * 1024, [".fb2"], [".pdf", ".html", ".md", ".docx", ".epub"]),
        Convert("mht", 256 * 1024, [".mht", ".mhtml"], [], bytes => _ = MhtmlDocument.Load(new MemoryStream(bytes)).ToImages().Count) with { GenerateSeeds = SeedGenerator.Mhtml },
        Convert("chm", 256 * 1024, [".chm"], [".pdf", ".md", ".epub"]) with { GenerateSeeds = () => [("book.chm", ChmFixture.Book())] },
    ];

    private static FuzzTarget Convert(string source, int maxSeedBytes, string[] seeds, string[] outputs, Action<byte[]>? images = null) =>
        new("convert-" + source, "Conversion of ." + source + " files to " + string.Join(", ", outputs.Select(output => output.TrimStart('.')))
            + (images is null ? "" : " and images"), seeds, bytes => {
            _ = Registered.Value;
            Exception? refusal = null;
            int written = 0;
            foreach (string output in outputs) Try(() => ConvertFile(bytes, "." + source, output));
            if (images is not null) Try(() => images(bytes));
            // An input that no output accepts is reported as refused, so it doesn't count as converted.
            if (written == 0 && refusal is not null) throw refusal;

            void Try(Action action) {
                try {
                    action();
                    written++;
                } catch (Exception exception) when (ContractExceptions.IsExpected(exception)) {
                    refusal ??= exception;
                }
            }
        }, MaxSeedBytes: maxSeedBytes);

    private static void ConvertFile(byte[] bytes, string source, string output) {
        string route = OfficeConverter.FindRoutes("source" + source, output)[0].Id;
        OfficeConverter.Convert(new MemoryStream(bytes, writable: false), OfficeConverter.GetFormat(source), Stream.Null, OfficeConverter.GetFormat(output),
            new OfficeConversionOptions { SourceName = "source" + source, TargetName = "output" + output, RouteId = route });
    }
}
