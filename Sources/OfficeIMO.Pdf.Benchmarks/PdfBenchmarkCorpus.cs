using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Drawing.HarfBuzz;
using OfficeIMO.Pdf;

internal static class PdfBenchmarkCorpus {
    internal const int PageCount = 60;
    internal static readonly IReadOnlyList<string> SerializationRequiredText = new[] {
        "Operational report 1",
        "Documents",
        "Validated",
        "Boundary list item 1 on page 1",
        "Boundary list item 1 on page 30",
        "Boundary list item 6 on page 60"
    };
    internal static readonly IReadOnlyList<string> HarfBuzzSerializationRequiredText = new[] {
        "Shaped report 1",
        "Shaped report 30",
        "Shaped report 60",
        "Repeated shaping must reuse one parsed font face"
    };
    private static readonly Lazy<byte[]> CarlitoRegular = new(
        static () => File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fonts", "Carlito-Regular.ttf")),
        isThreadSafe: true);

    internal static byte[] Create() {
        return CreateDocument(PdfObjectSerializationMode.Buffered).ToBytes();
    }

    /// <summary>Rewrites the mixed corpus with object streams and a cross-reference stream, as PDF 1.5+ producers do.</summary>
    internal static byte[] CreateXrefStreamVariant(byte[] corpus) {
        PdfOptimizationActionResult result = PdfOptimizer.Optimize(corpus, PdfOptimizationProfile.MaximumCompression);
        byte[] variant = result.Bytes;
        string structure = System.Text.Encoding.Latin1.GetString(variant);
        if (result.ReturnedOriginal || !result.CandidateUsesObjectStreams
            || !structure.Contains("/Type /XRef", StringComparison.Ordinal)
            || !structure.Contains("/Type /ObjStm", StringComparison.Ordinal)) {
            throw new InvalidOperationException("The xref-stream corpus variant does not use a cross-reference stream with object streams.");
        }

        ValidateReadableCorpus(variant, PageCount, SerializationRequiredText, "xref-stream corpus");
        return variant;
    }

    /// <summary>Creates the embedded Carlito corpus, whose Identity-H text decodes through a ToUnicode CMap.</summary>
    internal static byte[] CreateEmbeddedFontCorpus() {
        byte[] corpus = CreateHarfBuzzDocument().ToBytes();
        ValidateReadableCorpus(corpus, PageCount, HarfBuzzSerializationRequiredText, "embedded-font corpus");
        return corpus;
    }

    private static void ValidateReadableCorpus(byte[] corpus, int pageCount, IReadOnlyList<string> requiredText, string name) {
        PdfDocument document = PdfDocument.Load(corpus);
        if (document.Pages.Count != pageCount) {
            throw new InvalidOperationException($"The {name} has {document.Pages.Count} pages instead of {pageCount}.");
        }

        string text = document.ExtractText();
        foreach (string marker in requiredText) {
            if (!text.Contains(marker, StringComparison.Ordinal)) {
                throw new InvalidOperationException($"The {name} text is missing '{marker}'.");
            }
        }
    }

    internal static PdfDocument CreateDocument(PdfObjectSerializationMode objectSerializationMode) {
        byte[] image = CreateImage();
        var options = new PdfCreateOptions {
            CompressContentStreams = true,
            DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10),
            FileVersion = objectSerializationMode == PdfObjectSerializationMode.ForwardOnly
                ? PdfFileVersion.Pdf17
                : PdfFileVersion.Pdf14,
            ObjectSerializationMode = objectSerializationMode
        };
        PdfDocument pdfWithInfo = PdfDocument.Create(pdf => pdf.Content(content => {
            for (int page = 1; page <= PageCount; page++) {
                string[] boundaryItems = CreateBoundaryItems(page, page % 2 == 0 ? 6 : 5);
                content
                    .H1("Operational report " + page)
                    .Paragraph(paragraph => paragraph.AddText(
                    "This deterministic page exercises parsing, text extraction, inspection, diagnostics, " +
                    "stream decoding, page-tree traversal, vector projection, image reuse, and managed rendering."))
                    .Table(new[] {
                        new[] { "Metric", "Value", "Status" },
                        new[] { "Documents", (page * 37).ToString(), "Healthy" },
                        new[] { "Rules", (page * 11).ToString(), "Reviewed" },
                        new[] { "Signals", (page * 19).ToString(), "Observed" },
                        new[] { "Long value", "Wrapping content for table layout and width measurement on page " + page, "Measured" },
                        new[] { "Boundary", boundaryItems.Length.ToString(), "Validated" }
                    })
                    .List(boundaryItems)
                    .Row(row => row
                        .Gap(global::OfficeIMO.OfficeLength.Points(12))
                        .PercentColumn(50, column => column.NumberedList(boundaryItems.Take(3)))
                        .PercentColumn(50, column => column.List(boundaryItems.Skip(2).Take(3))))
                    .Rectangle(
                        global::OfficeIMO.OfficeLength.Points(180),
                        global::OfficeIMO.OfficeLength.Points(24),
                        strokeColor: global::OfficeIMO.OfficeColor.FromRgb(0, 64, 128),
                        strokeWidth: global::OfficeIMO.OfficeLength.Points(1.5),
                        fillColor: global::OfficeIMO.OfficeColor.FromRgb(220, 240, 252))
                    .Image(image, global::OfficeIMO.OfficeLength.Points(32), global::OfficeIMO.OfficeLength.Points(32), new PdfImageStyle { AltText = "Deterministic benchmark image" });
                if (page < PageCount) {
                    content.PageBreak();
                }
            }
        }), options);
        pdfWithInfo.UpdateProperties(new PdfDocumentProperties { Title = "OfficeIMO.Pdf mixed performance corpus" });
        PdfDocument document = pdfWithInfo;

        return document;
    }

    private static string[] CreateBoundaryItems(int page, int count) {
        var items = new string[count];
        for (int index = 0; index < count; index++) {
            items[index] = "Boundary list item " + (index + 1) + " on page " + page;
        }
        return items;
    }

    internal static PdfDocument CreateHarfBuzzDocument() {
        byte[] fontData = CarlitoRegular.Value;
        var options = new PdfCreateOptions {
            CompressContentStreams = true,
            DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10),
            FileVersion = PdfFileVersion.Pdf17,
            ObjectSerializationMode = PdfObjectSerializationMode.ForwardOnly,
            TextShapingMode = PdfTextShapingMode.LatinLigatures
        }.TextShapingProvider(OfficeHarfBuzzTextShapingProvider.Instance);
        options.RegisterFontFamily(
            PdfStandardFont.Helvetica,
            new PdfEmbeddedFontFamily("Carlito", fontData));
        const string shapedText =
            "Office affinity efficient official workflow: AVATAR, ffi, fi, fl. " +
            "Repeated shaping must reuse one parsed font face across measurement and drawing.";
        PdfDocument pdfWithInfo3 = PdfDocument.Create(pdf => pdf.Content(content => {
            for (int page = 1; page <= PageCount; page++) {
                content.H1("Shaped report " + page);
                for (int paragraph = 0; paragraph < 12; paragraph++) {
                    content.Paragraph(builder => builder.AddText(shapedText));
                }
                if (page < PageCount) {
                    content.PageBreak();
                }
            }
        }), options);
        pdfWithInfo3.UpdateProperties(new PdfDocumentProperties { Title = "OfficeIMO.Pdf HarfBuzz performance corpus" });
        PdfDocument document = pdfWithInfo3;

        return document;
    }

    private static byte[] CreateImage() {
        var image = new OfficeRasterImage(32, 32, OfficeColor.White);
        for (int y = 0; y < image.Height; y++) {
            for (int x = 0; x < image.Width; x++) {
                image.SetPixel(
                    x,
                    y,
                    OfficeColor.FromRgb(
                        (byte)(32 + (x * 6)),
                        (byte)(48 + (y * 5)),
                        (byte)(160 - ((x + y) * 2))));
            }
        }

        return OfficePngWriter.Encode(image);
    }
}
