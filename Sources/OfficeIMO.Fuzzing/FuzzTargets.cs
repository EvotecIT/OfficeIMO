using System.Diagnostics.CodeAnalysis;
using System.Text;
using OfficeIMO.Archives;
using OfficeIMO.BrowserData;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;
using OfficeIMO.Email;
using OfficeIMO.Email.Store;
using OfficeIMO.Epub;
using OfficeIMO.Excel;
using OfficeIMO.Html;
using OfficeIMO.Markdown;
using OfficeIMO.OneNote;
using OfficeIMO.OpenDocument;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Filters;
using OfficeIMO.PowerPoint;
using OfficeIMO.Reader;
using OfficeIMO.Reader.All;
using OfficeIMO.Rtf;
using OfficeIMO.Tests;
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
        new("msg", "EmailDocument.Load on Outlook MSG compound files", [".msg"], LoadEmail, SeedGenerator.Msg),
        new("pst", "EmailStore.Open on PST stores, reading every item", [], OpenEmailStore, SeedGenerator.Pst),
        new("zimbra", "EmailStore.Open on Zimbra exports, reading every item", [], OpenEmailStore, SeedGenerator.Zimbra),
        new("nsf", "EmailStore.Open on Notes and Domino databases with a repeating meeting, contacts and a group, reading every item", [], bytes => OpenEmailStore(bytes, "fuzz.nsf"), SeedGenerator.Nsf),
        new("mbox", "EmailMailbox.Load on mbox files", [".mbox"], bytes => _ = EmailMailbox.Load(bytes).Messages.Count, SeedGenerator.Mbox),
        new("dbx-olm", "EmailStore.Open on DBX and OLM stores, reading every item", [".dbx", ".olm"], bytes => OpenEmailStore(bytes, "fuzz.olm"), MaxSeedBytes: 512 * 1024),
        new("msf", "ThunderbirdSummary.Load on Thunderbird folder summaries", [".msf"], bytes => _ = ThunderbirdSummary.Load(new MemoryStream(bytes)).Messages.Count),
        new("recurrence", "IcsDocument.Load, then the occurrences of one year", [".ics"], ExpandOccurrences, MaxSeedBytes: 64 * 1024),
        new("bookmarks", "BrowserBookmarks.Load on bookmark files, then saving them and reading the copy", [], LoadBookmarks, SeedGenerator.Bookmarks),
        new("zip", "ArchiveReader.Open on ZIP archives, then every member", [".zip"], bytes => InspectArchive(bytes, "correct horse")),
        new("7z", "ArchiveReader.Open on 7z archives, then every member", [".7z"], InspectArchive, RepairChecksums: Checksums.Repair),
        new("rar", "ArchiveReader.Open on RAR 5 and RAR 1.5-4.x archives, then every member", [".rar"], bytes => InspectArchive(bytes, "secret"), RepairChecksums: Checksums.Repair),
        new("tar", "ArchiveReader.Open on tar archives, then every member", [".tar"], InspectArchive, RepairChecksums: Checksums.Repair),
        new("cab-cpio-ar", "ArchiveReader.Open on CAB, cpio, ar and XAR archives, then every member", [".cab", ".cpio", ".ar", ".a", ".deb", ".xar", ".pkg"], InspectArchive),
        new("iso-wim", "ArchiveReader.Open on ISO 9660, UDF and WIM images, then every member", [".iso", ".wim"], InspectArchive, RepairChecksums: Checksums.Repair),
        new("gzip", "ArchiveCodec.Decompress for gzip", [".gz"], bytes => ArchiveCodec.Decompress(new MemoryStream(bytes), Stream.Null, Method(ArchiveCompression.GZip))),
        new("zstd", "ArchiveCodec.Decompress for Zstandard", [".zst"], bytes => ArchiveCodec.Decompress(new MemoryStream(bytes), Stream.Null, Method(ArchiveCompression.Zstandard))),
        new("xz", "ArchiveCodec.Decompress for xz and lzip", [".xz", ".lz"], DecompressXz, RepairChecksums: Checksums.Repair),
        new("bzip2", "ArchiveCodec.Decompress for bzip2", [".bz2"], bytes => ArchiveCodec.Decompress(new MemoryStream(bytes), Stream.Null, Method(ArchiveCompression.BZip2))),
        new("lz4", "ArchiveCodec.Decompress for LZ4", [".lz4"], bytes => ArchiveCodec.Decompress(new MemoryStream(bytes), Stream.Null, Method(ArchiveCompression.Lz4)), RepairChecksums: Checksums.Repair),
        new("html", "HtmlConversionDocument.Parse", [".html", ".htm", ".xhtml"], bytes => HtmlConversionDocument.Parse(Text(bytes)), MaxSeedBytes: 64 * 1024),
        new("markdown", "MarkdownDocument.Parse and HTML rendering", [".md"], ParseMarkdown, MaxSeedBytes: 32 * 1024),
        new("epub", "EpubDocument.Load", [".epub"], bytes => _ = EpubDocument.Load(new MemoryStream(bytes)).Chapters.Count, SeedGenerator.Epub),
        new("odf", "OdfDocument.Load on OpenDocument packages", [".odt", ".ods", ".odp", ".odg"], bytes => OdfDocument.Load(new MemoryStream(bytes)).Dispose()),
        new("onenote", "OneNoteSection.Load on .one sections", [".one"], bytes => OneNoteSection.Load(new MemoryStream(bytes)).Dispose(), MaxSeedBytes: 1024 * 1024),
        new("visio", "VisioDocument.Load and shape enumeration", [".vsdx", ".vsdm", ".vssx"], LoadVisio, MaxSeedBytes: 512 * 1024),
        Image("jpeg", ".jpg", ".jpeg"),
        Image("png-gif-bmp", ".png", ".gif", ".bmp", ".ico", ".ppm", ".pbm", ".pgm"),
        Image("tiff", ".tif", ".tiff"),
        Image("webp", ".webp"),
        Image("avif-heif", ".avif", ".heic", ".heif") with { GenerateSeeds = SeedGenerator.HeifGrid },
        new("jpeg2000", "The JPEG 2000 decoder that PDF images use, on .jp2, .j2k and .j2c", [".jp2", ".j2k", ".j2c"], DecodeJpeg2000),
        Image("jpeg-xr", ".jxr", ".wdp"),
        new("svg", "OfficeSvgDrawingReader.TryRead", [".svg"], bytes => Accept(OfficeSvgDrawingReader.TryRead(bytes, out _)), MaxSeedBytes: 64 * 1024),
        new("metafile", "EMF and WMF conversion to SVG", [".emf", ".wmf"], bytes => Accept(OfficeMetafileSvgConverter.TryConvert(bytes, out _)), SeedGenerator.Metafiles),
        new("font", "OfficeTrueTypeFont.TryLoad on fonts and WOFF containers, then outlines", [".ttf", ".otf", ".ttc", ".woff", ".woff2"], LoadFont),
        new("jbig2", "Decoding of the JBIG2 segments of a PDF image", [".jbig2"], DecodeJbig2, ConvertSeed: Jbig2EmbeddedStream.FromFile),
        Reader("visio-binary", "source.vsd", 512 * 1024, ".vsd", ".vss", ".vst"),
        Reader("xps", "source.xps", 256 * 1024, ".xps", ".oxps"),
        Reader("djvu", "source.djvu", 256 * 1024, ".djvu", ".djv"),
        Reader("mobi", "source.mobi", 256 * 1024, ".mobi", ".azw3", ".pdb", ".prc"),
        Reader("fb2", "source.fb2", 256 * 1024, ".fb2"),
        Reader("dbf", "source.dbf", 256 * 1024, ".dbf"),
        Reader("xlsb", "source.xlsb", 256 * 1024, ".xlsb"),
        Reader("wordperfect", "source.wpd", 256 * 1024, ".wpd", ".wp"),
        new("old-word-processors", "OfficeDocumentReader.ReadDocument on Works, Write, Ami Pro, WordStar and Word Pro files", [], ReadOldWordProcessors, SeedGenerator.OldWordProcessors),
        Reader("works-sheet", "source.wks", 256 * 1024, ".wks"),
        Reader("lotus-123", "source.123", 256 * 1024, ".123"),
        Reader("quattro-pro", "source.wb1", 256 * 1024, ".wb1"),
        Reader("sylk", "source.slk", 256 * 1024, ".slk"),
        Reader("dif", "source.dif", 256 * 1024, ".dif"),
        Reader("vcard", "source.vcf", 64 * 1024, ".vcf"),
        Reader("icalendar", "source.ics", 64 * 1024, ".ics"),
        new("tnef", "EmailDocument.Load on TNEF (winmail.dat)", [".tnef"], LoadEmail, SeedGenerator.Tnef),
        .. EmailTargets.All,
        .. ArchiveTargets.All,
        .. BrowserTargets.All,
        .. ConversionTargets.All,
    ];

    public static FuzzTarget? Find(string name) =>
        All.FirstOrDefault(target => string.Equals(target.Name, name, StringComparison.OrdinalIgnoreCase));

    private static readonly OfficeDocumentReader AllFormats = new OfficeDocumentReaderBuilder().AddAllOfficeIMOHandlers().Build();

    /// <summary>A format read the way a host reads an uploaded file: through the reader for all formats, by file name.</summary>
    private static FuzzTarget Reader(string name, string fileName, int maxSeedBytes, params string[] extensions) =>
        new(name, "OfficeDocumentReader.ReadDocument on " + string.Join(", ", extensions), extensions,
            bytes => _ = AllFormats.ReadDocument(bytes, fileName).Chunks.Count, MaxSeedBytes: maxSeedBytes);

    // The extension decides between these formats, so every input is read under each of them.
    private static void ReadOldWordProcessors(byte[] bytes) {
        bool accepted = false;
        foreach (string extension in new[] { ".wps", ".wri", ".sam", ".ws", ".lwp" }) {
            try {
                _ = AllFormats.ReadDocument(bytes, "source" + extension).Chunks.Count;
                accepted = true;
            } catch (Exception exception) when (ContractExceptions.IsExpected(exception)) {
                // The next format may still accept the input.
            }
        }
        Accept(accepted);
    }

    private static FuzzTarget Image(string name, params string[] extensions) =>
        new(name, "Raster decoding, frames and metadata for " + string.Join(", ", extensions), extensions, DecodeImage, MaxSeedBytes: 64 * 1024);

    private static void DecodeImage(byte[] bytes) {
        OfficeImageReader.TryIdentify(new MemoryStream(bytes), null, out _);
        try {
            _ = OfficeImageMetadata.Read(bytes);
        } catch (FormatException) {
            // The metadata reader reports damaged containers and profiles this way.
        }
        Accept(OfficeRasterImageDecoder.TryDecodeFrames(bytes, out _));
    }

    // The raster pipeline refuses most JPEG 2000 files from their headers, so the decoder runs directly.
    private static void DecodeJpeg2000(byte[] bytes) {
        OfficeRasterImageDecoder.TryDecodeFrames(bytes, out _);
        Accept(OfficeJpeg2000Decoder.TryDecode(bytes, new OfficeJpeg2000DecodeOptions(), out _));
    }

    private static void LoadFont(byte[] bytes) {
        byte[] data = OfficeFontContainerDecoder.TryDecodeToOpenType(bytes, out byte[] decoded, out _, out _) ? decoded : bytes;
        Accept(OfficeTrueTypeFont.TryLoad(data, out OfficeTrueTypeFont? font));
        _ = font!.Measure("Office fi 0123", 12);
        _ = font.GetTextContours("Office fi 0123", 0, 0, 12).Count;
    }

    // Rendering a PDF page would hide a failed decode, so the decoder runs directly. The size covers the fixtures.
    private static void DecodeJbig2(byte[] bytes) =>
        Jbig2Decoder.Decode(bytes, null, 399, 400, 64 * 1024 * 1024, CancellationToken.None);

    /// <summary>Reports an input that a Try method refused, so a run shows how many seeds the target really reads.</summary>
    internal static void Accept([DoesNotReturnIf(false)] bool accepted) {
        if (!accepted) throw new InvalidDataException("The input was refused.");
    }

    internal static string Text(byte[] bytes) => Encoding.UTF8.GetString(bytes);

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

    private static void OpenEmailStore(byte[] bytes) => OpenEmailStore(bytes, "fuzz.bin");

    internal static void OpenEmailStore(byte[] bytes, string sourceName) {
        using EmailStore session = EmailStore.Open(new MemoryStream(bytes), new EmailStoreReaderOptions { SourceName = sourceName });
        ReadItems(session);
    }

    internal static void ReadItems(EmailStore session) {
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

    private static void ExpandOccurrences(byte[] bytes) {
        IcsDocument calendar = IcsDocument.Load(new MemoryStream(bytes));
        _ = calendar.ExpandOccurrences(new DateTimeOffset(2026, 1, 1, 0, 0, 0, TimeSpan.Zero), new DateTimeOffset(2027, 1, 1, 0, 0, 0, TimeSpan.Zero)).Occurrences.Count;
    }

    // What was read has to come back the same from the format that holds everything.
    private static void LoadBookmarks(byte[] bytes) {
        BrowserBookmarks bookmarks = BrowserBookmarks.Load(new MemoryStream(bytes));
        var options = new BrowserBookmarksSaveOptions { Format = BrowserBookmarkFormat.FirefoxJson };
        BrowserBookmarks copy = BrowserBookmarks.Load(new MemoryStream(bookmarks.ToBytes(options)));
        if (!bookmarks.GetBookmarks().Select(static item => item.Url).SequenceEqual(copy.GetBookmarks().Select(static item => item.Url))) {
            throw new InvalidOperationException("The saved bookmarks differ from the ones that were read.");
        }
    }

    private static void InspectArchive(byte[] bytes) => InspectArchive(bytes, password: null);

    // The passwords are those of the encrypted fixtures, so the seeds reach the decoders behind the ciphers.
    private static void InspectArchive(byte[] bytes, string? password) {
        using ArchiveReader inspection = ArchiveReader.Open(new MemoryStream(bytes), new ArchiveReaderOptions { Password = password });
        for (int ordinal = 0; ordinal < inspection.Entries.Count && ordinal < 64; ordinal++) {
            if (inspection.Entries[ordinal] is { IsDirectory: true } or { Diagnostic: not null }) continue;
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
