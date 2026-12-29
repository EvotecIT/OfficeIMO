using System.Globalization;
using System.Text;
using System.Threading;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

/// <summary>Malformed or unusually deep files must fail with typed rejections or render what they can, never hang or crash.</summary>
public sealed class PdfMalformedInputHardeningTests {
    private const string HelveticaResources = "<< /Font << /F1 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >> >>";

    [Fact]
    public void Load_RejectsStreamKeywordAtEndOfInputWithoutLooping() {
        byte[] pdf = Encoding.ASCII.GetBytes("%PDF-1.7\n1 0 obj\ntrailer\n<< /Root 1 0 R /Length 1 0 R >>\nstream");
        using var stop = new CancellationTokenSource(TimeSpan.FromMinutes(1));

        Assert.Throws<OfficeInvalidFileException>(() => PdfDocument.Load(new MemoryStream(pdf), null, stop.Token).Pages.Count);
    }

    [Fact]
    public void Render_FollowsPageTreeParentCycleOnce() {
        byte[] pdf = BuildPdf(
            "<< /Type /Catalog /Pages 2 0 R >>",
            "<< /Type /Pages /Kids [3 0 R] /Count 1 /Parent 2 0 R >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Contents 4 0 R >>",
            Stream("BT /F1 12 Tf 10 100 Td (Loop) Tj ET"));

        PdfPageRenderResult result = Render(pdf);

        Assert.True(result.Succeeded);
    }

    [Fact]
    public void ExtractPages_ValidatesLongOutlineChainsWithoutRecursion() {
        const int items = 20_000;
        const int firstItem = 6;
        var objects = new List<string?> {
            "<< /Type /Catalog /Pages 2 0 R /Outlines 5 0 R >>",
            "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Resources " + HelveticaResources + " /Contents 4 0 R >>",
            Stream("BT /F1 12 Tf 10 100 Td (Outlined) Tj ET"),
            "<< /Type /Outlines /First " + firstItem + " 0 R /Last " + (firstItem + items - 1) + " 0 R /Count " + items + " >>"
        };
        for (int index = 0; index < items; index++) {
            int number = firstItem + index;
            objects.Add("<< /Title (Item " + index.ToString(CultureInfo.InvariantCulture) + ") /Parent 5 0 R /Dest [3 0 R /Fit]" +
                (index > 0 ? " /Prev " + (number - 1) + " 0 R" : string.Empty) +
                (index < items - 1 ? " /Next " + (number + 1) + " 0 R" : string.Empty) + " >>");
        }

        PdfDocument extracted = PdfDocument.Load(new MemoryStream(BuildPdf(objects))).Pages.Extract(OfficePageSelector.From(1));

        Assert.Single(PdfDocument.Load(new MemoryStream(extracted.ToBytes())).Pages);
    }

    [Fact]
    public void Render_SkipsTransparencyGroupsNestedBeyondTheThreadStack() {
        // Real papers nest a few dozen isolated groups; each level takes tens of kilobytes of stack in the projection.
        const int depth = 100;
        const int firstForm = 5;
        var objects = new List<string?> {
            "<< /Type /Catalog /Pages 2 0 R >>",
            "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Resources << /XObject << /X " + firstForm + " 0 R >> >> /Contents 4 0 R >>",
            Stream("0 0 1 rg 0 0 50 50 re f /X Do")
        };
        for (int level = 0; level < depth; level++) {
            bool innermost = level == depth - 1;
            string content = innermost ? "1 0 0 rg 20 20 100 100 re f" : "/X Do";
            string resources = innermost ? "<< >>" : "<< /XObject << /X " + (firstForm + level + 1) + " 0 R >> >>";
            objects.Add("<< /Type /XObject /Subtype /Form /BBox [0 0 200 200] /Group << /S /Transparency /I true >> /Resources " +
                resources + " /Length " + content.Length + " >>\nstream\n" + content + "\nendstream");
        }
        byte[] pdf = BuildPdf(objects);

        PdfPageRenderResult result = RunOnThreadWithStack(1024 * 1024, () => Render(pdf));

        Assert.True(result.Succeeded);
        Assert.Contains(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == "render.resource.form-nesting-stack-limit");
    }

    [Fact]
    public void ExtractTextAndRender_SkipStrayCharactersInContentHexStrings() {
        byte[] pdf = BuildPdf(
            "<< /Type /Catalog /Pages 2 0 R >>",
            "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Resources " + HelveticaResources + " /Contents 4 0 R >>",
            Stream("BT /F1 12 Tf 10 100 Td <48 65 zz 6C 6C 6F> Tj ET"));

        Assert.Contains("Hello", PdfDocument.Load(new MemoryStream(pdf)).ExtractText(), StringComparison.Ordinal);
        Assert.True(Render(pdf).Succeeded);
    }

    [Fact]
    public void ExtractText_TreatsUnpairedSurrogateFromToUnicodeAsText() {
        const string cmap = "/CIDInit /ProcSet findresource begin 12 dict begin begincmap /CMapName /Lone def " +
            "1 begincodespacerange <00> <FF> endcodespacerange 1 beginbfchar <41> <D800> endbfchar endcmap " +
            "CMapName currentdict /CMap defineresource pop end end";
        byte[] pdf = BuildPdf(
            "<< /Type /Catalog /Pages 2 0 R >>",
            "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R >>",
            Stream("BT /F1 12 Tf 10 100 Td (A) Tj (Bc) Tj ET"),
            "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /ToUnicode 6 0 R >>",
            Stream(cmap));

        string text = PdfDocument.Load(new MemoryStream(pdf)).ExtractText();

        Assert.Contains("Bc", text, StringComparison.Ordinal);
    }

    [Fact]
    public void Render_DrawsPagesWithZeroAndNegativeFontSizes() {
        byte[] pdf = BuildPdf(
            "<< /Type /Catalog /Pages 2 0 R >>",
            "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Resources " + HelveticaResources + " /Contents 4 0 R >>",
            Stream("BT /F1 0 Tf 10 150 Td (Zero) Tj ET BT /F1 -12 Tf 10 120 Td (Negative) Tj ET BT /F1 12 Tf 10 100 Td (Visible) Tj ET"));

        Assert.True(Render(pdf).Succeeded);
    }

    [Fact]
    public void Render_SkipsAnnotationAppearanceWithoutBoundingBoxAndKeepsThePage() {
        byte[] pdf = BuildPdf(
            "<< /Type /Catalog /Pages 2 0 R >>",
            "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Annots [5 0 R] /Contents 4 0 R >>",
            Stream("0 0 1 rg 0 0 50 50 re f"),
            "<< /Type /Annot /Subtype /Square /Rect [10 10 100 100] /AP << /N 6 0 R >> >>",
            "<< /Type /XObject /Subtype /Form /Length 21 >>\nstream\n1 0 0 rg 0 0 9 9 re f\nendstream");

        PdfPageRenderResult result = Render(pdf);

        Assert.True(result.Succeeded);
        Assert.Contains(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == "render.resource.annotation-appearance-missing");
    }

    [Fact]
    public void Render_OmitsAnElementBeyondTheRasterWorkLimitAndKeepsThePage() {
        // Every edge of the zig-zag spans the whole page, so each pixel row crosses all of them.
        var path = new StringBuilder("1 0 0 rg 0 0 m ");
        for (int index = 1; index <= 9000; index++) {
            path.Append((index * 0.001D).ToString("0.000", CultureInfo.InvariantCulture)).Append(index % 2 == 0 ? " 0 l " : " 100 l ");
        }
        path.Append("h f 0 0 1 rg 10 0 10 50 re f");
        byte[] pdf = BuildPdf(
            "<< /Type /Catalog /Pages 2 0 R >>",
            "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 20 100] /Contents 4 0 R >>",
            Stream(path.ToString()));

        PdfPageRenderResult result = Render(pdf, scale: 60D);

        Assert.True(result.Succeeded);
        Assert.Contains(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == "render.raster.element-work-limit");
    }

    [Fact]
    public void ExtractPages_BlocksStructureTreesTheOrganizerCannotRetarget() {
        byte[] directElement = BuildPdf(
            "<< /Type /Catalog /Pages 2 0 R /StructTreeRoot 5 0 R /MarkInfo << /Marked true >> >>",
            "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Resources " + HelveticaResources + " /Contents 4 0 R >>",
            Stream("BT /F1 12 Tf 10 100 Td (Tagged) Tj ET"),
            "<< /Type /StructTreeRoot /K << /Type /StructElem /S /P /Pg 3 0 R /K 0 >> >>");

        Assert.Throws<PdfMutationBlockedException>(() => PdfDocument.Load(new MemoryStream(directElement)).Pages.Extract(OfficePageSelector.From(1)));
    }

    [Fact]
    public void ExtractPages_KeepsTaggedPagesWhenTheTrailerInfoObjectIsMissing() {
        byte[] pdf = BuildPdf(new[] {
            "<< /Type /Catalog /Pages 2 0 R /StructTreeRoot 5 0 R /MarkInfo << /Marked true >> >>",
            "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Resources " + HelveticaResources + " /Contents 4 0 R /StructParents 0 >>",
            Stream("/P << /MCID 0 >> BDC BT /F1 12 Tf 10 100 Td (Tagged) Tj ET EMC"),
            "<< /Type /StructTreeRoot /K 6 0 R >>",
            "<< /Type /StructElem /S /P /P 5 0 R /Pg 3 0 R /K 0 >>"
        }, " /Info 9 0 R");

        PdfDocument extracted = PdfDocument.Load(new MemoryStream(pdf)).Pages.Extract(OfficePageSelector.From(1));

        Assert.Contains("Tagged", PdfDocument.Load(new MemoryStream(extracted.ToBytes())).ExtractText(), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(nameof(PdfReadLimits.MaxObjectCharacters))]
    [InlineData(nameof(PdfReadLimits.MaxTokensPerObject))]
    public void ReadLimits_DefaultsAcceptLargeObjectsThatTheUntrustedProfileRejects(string limitName) {
        // One 1.5 million character token, like a large inline image or font program written as a string, or a
        // structure parent tree with 40,000 entries in one /Nums array (120,000 tokens).
        string largeObject = limitName == nameof(PdfReadLimits.MaxObjectCharacters)
            ? "(" + new string('A', 1_500_000) + ")"
            : "<< /Nums [" + string.Concat(Enumerable.Range(0, 40_000).Select(static index =>
                index.ToString(CultureInfo.InvariantCulture) + " 4 0 R ")) + "] >>";
        byte[] pdf = BuildPdf(
            "<< /Type /Catalog /Pages 2 0 R >>",
            "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Resources " + HelveticaResources + " /Contents 4 0 R /PieceInfo << /Data 5 0 R >> >>",
            Stream("BT /F1 12 Tf 10 100 Td (Large) Tj ET"),
            largeObject);

        Assert.Contains("Large", PdfDocument.Load(new MemoryStream(pdf)).ExtractText(), StringComparison.Ordinal);
        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            PdfDocument.Load(new MemoryStream(pdf), PdfLoadOptions.UntrustedDefaults).Pages.Count);
        Assert.Equal(limitName, exception.LimitName);
    }

    // Lenient plain extraction leaves out a page content stream it cannot decode and keeps the page's other streams.
    // Strict parsing fails, and a stream with a JBIG2 (or CCITTFax) filter, whose decoder can report exhausted resources
    // as damaged data, still fails the read. An output intent makes the read scan the page content for transparency
    // first; that scan leaves out the same stream.
    [Theory]
    [InlineData("/Filter /Flatedecode", true, false)]
    [InlineData("/Filter /FlateDecode", true, false)]
    [InlineData("/Filter /FlateDecode", true, true)]
    [InlineData("/Filter /JBIG2Decode", false, false)]
    public void ExtractText_LeavesOutAPageContentStreamItCannotDecode(string filter, bool skipped, bool outputIntent) {
        const string damaged = "not a compressed content stream";
        byte[] pdf = BuildPdf(
            "<< /Type /Catalog /Pages 2 0 R" + (outputIntent ? " /OutputIntents [<< /Type /OutputIntent /S /GTS_PDFA1 /DestOutputProfile 0 >>]" : "") + " >>",
            "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Resources " + HelveticaResources + " /Contents [4 0 R 5 0 R] >>",
            "<< /Length " + damaged.Length.ToString(CultureInfo.InvariantCulture) + " " + filter + " >>\nstream\n" + damaged + "\nendstream",
            Stream("BT /F1 12 Tf 10 100 Td (Readable) Tj ET"));

        if (skipped) {
            Assert.Equal("Readable", PdfDocument.Load(new MemoryStream(pdf)).ExtractText().Trim());
        } else {
            Assert.Throws<InvalidDataException>(() => PdfDocument.Load(new MemoryStream(pdf)).ExtractText());
        }
        Assert.Throws<InvalidDataException>(() =>
            PdfDocument.Load(new MemoryStream(pdf), new PdfLoadOptions { ParsingMode = PdfParsingMode.Strict }).ExtractText());
    }

    [Fact]
    public void ExtractText_StopsAtAnOptionalContentGroupArrayThatContainsItself() {
        byte[] pdf = BuildPdf(
            "<< /Type /Catalog /Pages 2 0 R /OCProperties << /OCGs [7 0 R] /D << /OFF [7 0 R] >> >> >>",
            "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Resources << /Font << /F1 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >> /Properties << /P1 5 0 R >> >> /Contents 4 0 R >>",
            Stream("BT /F1 12 Tf 10 150 Td (Always) Tj ET /OC /P1 BDC BT /F1 12 Tf 10 100 Td (Layered) Tj ET EMC"),
            "<< /Type /OCMD /OCGs 6 0 R >>",
            "[6 0 R]",
            "<< /Type /OCG /Name (Layer) >>");

        Assert.Contains("Always", PdfDocument.Load(new MemoryStream(pdf)).ExtractText(), StringComparison.Ordinal);
    }

    [Fact]
    public void ExtractPagesAndMerge_FollowLongMetadataChainsWithoutRecursion() {
        byte[] pdf = BuildPdf(LongChain(
            "<< /Type /Catalog /Pages 2 0 R /OutputIntents [<< /Type /OutputIntent /S /GTS_PDFX /OutputConditionIdentifier (Print) /Extra 5 0 R >>] >>",
            static next => "[" + next + "]"));

        PdfDocument extracted = PdfDocument.Load(new MemoryStream(pdf)).Pages.Extract(OfficePageSelector.From(1));
        byte[] merged = PdfMerger.Merge(new PdfMergeOptions {
            Policy = new PdfMergePolicy { CatalogState = PdfMergeStructureMode.Combine }
        }, pdf, pdf);

        Assert.Single(PdfDocument.Load(new MemoryStream(extracted.ToBytes())).Pages);
        Assert.Equal(2, PdfDocument.Load(new MemoryStream(merged)).Pages.Count);
    }

    [Fact]
    public void RedactionAndImageEditing_StopAtAContentArrayThatContainsItself() {
        PdfDocument document = PdfDocument.Load(new MemoryStream(BuildPdf(
            "<< /Type /Catalog /Pages 2 0 R >>",
            "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Resources << /Font << /F1 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >> /XObject << /Im1 6 0 R >> >> /Contents 5 0 R >>",
            Stream("BT /F1 12 Tf 10 150 Td (Secret kept) Tj ET q 20 0 0 20 10 10 cm /Im1 Do Q"),
            "[4 0 R 5 0 R]",
            "<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceGray /BitsPerComponent 8 /Length 1 >>\nstream\nA\nendstream")));
        PdfRedactionPlan plan = document.Redactions.Search(new PdfRedactionSearchOptions {
            TextSelection = PdfRedactionTextSelection.MatchedGlyphs
        }.AddLiteral("Secret"));

        string redacted = document.Redactions.Apply(plan).ToDocument().ExtractText();
        PdfImageEditResult removed = document.Images.Remove(Assert.Single(document.Images.GetPlacements()));

        Assert.Equal("kept", redacted.Trim());
        Assert.Empty(removed.Document.Images.GetPlacements());
    }

    [Fact]
    public void ImageEditing_ReadsARepeatedContentArrayEachTimeAndRefusesEndlessNesting() {
        // The second pass over the first array closes the marked content that the other array opened.
        PdfDocument repeated = Document("[8 0 R 9 0 R 8 0 R 7 0 R]", "[5 0 R]", "[6 0 R]");
        PdfImageEditResult removed = repeated.Images.Remove(Assert.Single(repeated.Images.GetPlacements()));
        Assert.Empty(removed.Document.Images.GetPlacements());

        // Every array names the next one twice, so 40 small objects stand for 2^40 streams.
        string[] doubling = Enumerable.Range(0, 40).Select(static index => index == 39 ? "[5 0 R]" : $"[{index + 9} 0 R {index + 9} 0 R]").ToArray();
        PdfDocument endless = Document("[7 0 R 8 0 R]", doubling);
        Assert.Throws<OfficeLimitExceededException>(() => endless.Images.Remove(Assert.Single(endless.Images.GetPlacements())));

        static PdfDocument Document(string contents, params string[] arrays) => PdfDocument.Load(new MemoryStream(BuildPdf(new string?[] {
            "<< /Type /Catalog /Pages 2 0 R >>",
            "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Resources << /XObject << /Im1 4 0 R >> >> /Contents " + contents + " >>",
            "<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceGray /BitsPerComponent 8 /Length 1 >>\nstream\nA\nendstream",
            Stream("EMC"),
            Stream("/Span BMC"),
            Stream("q 20 0 0 20 10 10 cm /Im1 Do Q")
        }.Concat(arrays).ToArray())));
    }

    [Fact]
    public void CatalogMetadata_IsRefusedForAWrongGenerationBesideAValidReference() {
        var map = new Dictionary<int, PdfIndirectObject> { [5] = new PdfIndirectObject(5, 0, new PdfDictionary()) };
        var intents = new PdfArray();
        intents.Items.Add(new PdfReference(5, 1));
        intents.Items.Add(new PdfReference(5, 0));

        Assert.False(PdfSyntax.IsSupportedCatalogMetadataGraph(map, intents, new HashSet<int>(), CancellationToken.None));
    }

    [Fact]
    public void Optimize_LinearizesLongObjectChainsWithoutRecursion() {
        byte[] pdf = BuildPdf(LongChain("<< /Type /Catalog /Pages 2 0 R /Outlines 5 0 R >>",
            static next => "<< /Title (Item) /Dest [3 0 R /Fit] /Next " + next + " >>"));

        PdfOptimizationActionResult result = PdfOptimizer.Optimize(pdf, PdfOptimizationProfile.Web);

        Assert.True(result.CandidateLinearized);
    }

    /// <summary>One page and, from object 5, a chain of indirect objects far longer than the call stack allows.</summary>
    private static List<string?> LongChain(string catalog, Func<string, string> link) {
        const int length = 60_000;
        var objects = new List<string?> {
            catalog,
            "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Contents 4 0 R >>",
            Stream("0 0 10 10 re f")
        };
        for (int index = 0; index < length; index++) {
            objects.Add(link(index == length - 1 ? "null" : (objects.Count + 2).ToString(CultureInfo.InvariantCulture) + " 0 R"));
        }
        return objects;
    }

    private static PdfPageRenderResult Render(byte[] pdf, double scale = 72 / 96D) =>
        PdfDocument.Load(new MemoryStream(pdf)).Render.Pages(new PdfImageExportOptions { PageSelector = OfficePageSelector.Parse("1"), Scale = scale, Format = OfficeImageExportFormat.Png, ContinueOnError = false })[0];

    private static T RunOnThreadWithStack<T>(int stackBytes, Func<T> action) {
        T result = default!;
        Exception? failure = null;
        var thread = new Thread(() => {
            try {
                result = action();
            } catch (Exception exception) {
                failure = exception;
            }
        }, stackBytes);
        thread.Start();
        thread.Join();
        if (failure != null) System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(failure).Throw();
        return result;
    }

    private static string Stream(string content) =>
        "<< /Length " + content.Length.ToString(CultureInfo.InvariantCulture) + " >>\nstream\n" + content + "\nendstream";

    private static byte[] BuildPdf(params string[] objects) => BuildPdf((IReadOnlyList<string?>)objects);

    private static byte[] BuildPdf(IReadOnlyList<string?> objects, string trailerEntries = "") {
        var pdf = new StringBuilder("%PDF-1.7\n");
        var offsets = new int[objects.Count];
        for (int index = 0; index < objects.Count; index++) {
            if (objects[index] is not string value) continue;
            offsets[index] = pdf.Length;
            pdf.Append(index + 1).Append(" 0 obj\n").Append(value).Append("\nendobj\n");
        }
        int xref = pdf.Length;
        pdf.Append("xref\n0 ").Append(objects.Count + 1).Append("\n0000000000 65535 f \n");
        for (int index = 0; index < objects.Count; index++) {
            pdf.Append(objects[index] is null
                ? "0000000000 65535 f \n"
                : offsets[index].ToString("D10", CultureInfo.InvariantCulture) + " 00000 n \n");
        }
        pdf.Append("trailer << /Root 1 0 R /Size ").Append(objects.Count + 1).Append(trailerEntries).Append(" >>\nstartxref\n").Append(xref).Append("\n%%EOF\n");
        return Encoding.ASCII.GetBytes(pdf.ToString());
    }
}
