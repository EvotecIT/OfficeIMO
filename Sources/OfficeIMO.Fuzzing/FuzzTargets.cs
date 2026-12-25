using System.Text;
using OfficeIMO.Archives;
using OfficeIMO.Email;
using OfficeIMO.Email.Store;
using OfficeIMO.Epub;
using OfficeIMO.Excel;
using OfficeIMO.Html;
using OfficeIMO.Markdown;
using OfficeIMO.OneNote;
using OfficeIMO.OpenDocument;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.Rtf;
using OfficeIMO.Visio;
using OfficeIMO.Word;

namespace OfficeIMO.Fuzzing;

/// <summary>Every fuzz target. Each one calls the public API a host would call for an uploaded file.</summary>
internal static class FuzzTargets {
    public static IReadOnlyList<FuzzTarget> All { get; } = [
        new("docx", "WordDocument.Load on Open XML word-processing packages", [".docx", ".docm", ".dotx"], LoadWord),
        new("xlsx", "ExcelDocument.Load on Open XML spreadsheet packages", [".xlsx", ".xlsm", ".xltx"], LoadExcel),
        new("pptx", "PowerPointDocument.Load on Open XML presentation packages", [".pptx", ".pptm", ".potx"], LoadPowerPoint),
        new("doc", "WordDocument.Load on legacy Word 97-2003 compound files", [".doc", ".dot"], LoadWord, MaxSeedBytes: 512 * 1024),
        new("xls", "ExcelDocument.Load on legacy BIFF workbooks", [".xls", ".xlt"], LoadExcel, MaxSeedBytes: 512 * 1024),
        new("ppt", "PowerPointDocument.Load on legacy PowerPoint 97-2003 compound files", [".ppt", ".pps"], LoadPowerPoint, MaxSeedBytes: 512 * 1024),
        new("pdf-load", "PdfDocument.Load and page enumeration", [".pdf"], LoadPdf),
        new("pdf-text", "PdfDocument.Load then ExtractText", [".pdf"], ExtractPdfText),
        new("pdf-render", "PdfDocument.Load then Render.Pages for the first page", [".pdf"], RenderPdf),
        new("rtf", "RtfDocument.Load", [".rtf"], bytes => RtfDocument.Load(bytes)),
        new("eml", "EmailDocument.Load on MIME messages", [".eml"], LoadEmail),
        new("msg", "EmailDocument.Load on Outlook MSG compound files", [], LoadEmail, SeedGenerator.Msg),
        new("pst", "EmailStoreSession.Open on PST stores, reading every item", [], OpenEmailStore, SeedGenerator.Pst),
        new("zimbra", "EmailStoreSession.Open on Zimbra exports, reading every item", [], OpenEmailStore, SeedGenerator.Zimbra),
        new("mbox", "EmailMailbox.Load on mbox files", [".mbox"], bytes => _ = EmailMailbox.Load(bytes).Messages.Count, SeedGenerator.Mbox),
        new("zip", "ArchiveReader.Open on ZIP archives, then every member", [".zip"], InspectArchive),
        new("7z", "ArchiveReader.Open on 7z archives, then every member", [".7z"], InspectArchive),
        new("rar", "ArchiveReader.Open on RAR 5 and RAR 1.5-4.x archives, then every member", [".rar"], InspectArchive),
        new("tar", "ArchiveReader.Open on tar archives, then every member", [".tar"], InspectArchive),
        new("cab-cpio-ar", "ArchiveReader.Open on CAB, cpio, ar and XAR archives, then every member", [".cab", ".cpio", ".ar", ".a", ".deb", ".xar", ".pkg"], InspectArchive),
        new("gzip", "ArchiveCodec.Decompress for gzip", [".gz"], bytes => ArchiveCodec.Decompress(new MemoryStream(bytes), Stream.Null, Method(ArchiveCompression.GZip))),
        new("zstd", "ArchiveCodec.Decompress for Zstandard", [".zst"], bytes => ArchiveCodec.Decompress(new MemoryStream(bytes), Stream.Null, Method(ArchiveCompression.Zstandard))),
        new("xz", "ArchiveCodec.Decompress for xz and lzip", [".xz", ".lz"], DecompressXz),
        new("bzip2", "ArchiveCodec.Decompress for bzip2", [".bz2"], bytes => ArchiveCodec.Decompress(new MemoryStream(bytes), Stream.Null, Method(ArchiveCompression.BZip2))),
        new("lz4", "ArchiveCodec.Decompress for LZ4", [".lz4"], bytes => ArchiveCodec.Decompress(new MemoryStream(bytes), Stream.Null, Method(ArchiveCompression.Lz4))),
        new("html", "HtmlConversionDocument.Parse", [".html", ".htm", ".xhtml"], bytes => HtmlConversionDocument.Parse(Text(bytes)), MaxSeedBytes: 64 * 1024),
        new("markdown", "MarkdownDocument.Parse and HTML rendering", [".md"], ParseMarkdown, MaxSeedBytes: 32 * 1024),
        new("epub", "EpubDocument.Load", [".epub"], bytes => _ = EpubDocument.Load(new MemoryStream(bytes)).Chapters.Count, SeedGenerator.Epub),
        new("odf", "OdfDocument.Load on OpenDocument packages", [".odt", ".ods", ".odp", ".odg"], bytes => OdfDocument.Load(new MemoryStream(bytes)).Dispose()),
        new("onenote", "OneNoteSection.Load on .one sections", [".one"], bytes => OneNoteSection.Load(new MemoryStream(bytes)).Dispose(), MaxSeedBytes: 1024 * 1024),
        new("visio", "VisioDocument.Load and shape enumeration", [".vsdx", ".vsdm", ".vssx"], LoadVisio, MaxSeedBytes: 512 * 1024),
    ];

    public static FuzzTarget? Find(string name) =>
        All.FirstOrDefault(target => string.Equals(target.Name, name, StringComparison.OrdinalIgnoreCase));

    private static string Text(byte[] bytes) => Encoding.UTF8.GetString(bytes);

    private static void LoadWord(byte[] bytes) {
        using WordDocument document = WordDocument.Load(new MemoryStream(bytes));
        foreach (WordParagraph paragraph in document.Paragraphs) _ = paragraph.Text;
    }

    private static void LoadExcel(byte[] bytes) {
        using ExcelDocument document = ExcelDocument.Load(new MemoryStream(bytes));
        foreach (ExcelSheet sheet in document.Sheets) _ = sheet.Name;
    }

    private static void LoadPowerPoint(byte[] bytes) {
        using PowerPointDocument document = PowerPointDocument.Load(new MemoryStream(bytes));
        foreach (PowerPointSlide slide in document.Slides) _ = slide.Shapes.Count;
    }

    private static void LoadPdf(byte[] bytes) {
        PdfDocument document = PdfDocument.Load(bytes);
        _ = document.Pages.Count;
    }

    private static void ExtractPdfText(byte[] bytes) => _ = PdfDocument.Load(bytes).ExtractText();

    private static readonly PdfImageExportOptions FirstPageRender = new() {
        PageSelector = OfficeIMO.OfficePageSelector.Parse("1"), MaxOutputWidth = 256, MaxOutputHeight = 256, ContinueOnError = false
    };

    private static void RenderPdf(byte[] bytes) {
        PdfDocument document = PdfDocument.Load(bytes);
        // Asking for a page the document does not have is a caller error, not a parser one.
        if (document.Pages.Count > 0) _ = document.Render.Pages(FirstPageRender);
    }

    private static void LoadEmail(byte[] bytes) {
        EmailDocument document = EmailDocument.Load(bytes);
        _ = document.Subject;
    }

    private static void OpenEmailStore(byte[] bytes) {
        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(bytes), new EmailStoreReaderOptions { SourceName = "fuzz.bin" });
        int read = 0;
        foreach (EmailStoreItemReference reference in session.EnumerateItems()) {
            try {
                _ = session.ReadItem(reference);
            } catch (KeyNotFoundException) {
                // A contents-table row can name an item the store files elsewhere. The session still lists it for
                // recovery, and reading it reports the item as unavailable, as mailbox migration and search expect.
            }
            if (++read == 32) break;
        }
    }

    private static void InspectArchive(byte[] bytes) {
        using ArchiveReader inspection = ArchiveReader.Open(new MemoryStream(bytes));
        for (int ordinal = 0; ordinal < inspection.Entries.Count && ordinal < 64; ordinal++) {
            if (inspection.Entries[ordinal].IsDirectory) continue;
            using Stream member = inspection.OpenRead(ordinal);
            member.CopyTo(Stream.Null);
        }
    }

    private static ArchiveDecompressionOptions Method(ArchiveCompression method) => new() { Method = method };

    private static void DecompressXz(byte[] bytes) {
        if (bytes.Length >= 4 && bytes[0] == (byte)'L' && bytes[1] == (byte)'Z' && bytes[2] == (byte)'I' && bytes[3] == (byte)'P') {
            ArchiveCodec.Decompress(new MemoryStream(bytes), Stream.Null, Method(ArchiveCompression.Lzip));
        } else {
            ArchiveCodec.Decompress(new MemoryStream(bytes), Stream.Null, Method(ArchiveCompression.Xz));
        }
    }

    private static void ParseMarkdown(byte[] bytes) {
        MarkdownDocument document = MarkdownDocument.Parse(Text(bytes));
        _ = document.ToHtml();
    }

    private static void LoadVisio(byte[] bytes) {
        using VisioDocument document = VisioDocument.Load(new MemoryStream(bytes));
        foreach (VisioPage page in document.Pages) _ = page.Shapes.Count;
    }
}
