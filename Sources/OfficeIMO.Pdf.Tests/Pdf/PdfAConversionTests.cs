using System.Globalization;
using System.Text;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfAConversionTests {
    [Theory]
    [InlineData(PdfComplianceProfile.PdfA1B, "1b")]
    [InlineData(PdfComplianceProfile.PdfA2B, "2b")]
    [InlineData(PdfComplianceProfile.PdfA2U, "2u")]
    [InlineData(PdfComplianceProfile.PdfA3B, "3b")]
    [InlineData(PdfComplianceProfile.PdfA3U, "3u")]
    public void ConvertToPdfA_RemovesActiveContentAndFixesStructureWithoutMovingContent(PdfComplianceProfile profile, string flavour) {
        byte[] source = RawPdf.Build(
            content: RawPdf.Lzw("1 0 0 rg 20 20 80 80 re f\n"),
            contentFilter: "/Filter /LZWDecode",
            pageEntries: "/Annots [5 0 R 6 0 R] /AA << /O 7 0 R >>",
            catalogEntries: "/OpenAction 7 0 R /AA << /WC 7 0 R >> /NeedsRendering true /Names << /JavaScript << /Names [(init) 7 0 R] >> >>",
            extraObjects: new[] {
                "<< /Type /Annot /Subtype /Link /Rect [20 20 100 100] /Border [0 0 0] /A 7 0 R >>",
                "<< /Type /Annot /Subtype /Text /Rect [10 150 30 170] /F 2 /Contents (hidden note) >>",
                "<< /S /JavaScript /JS (app.alert\\('x'\\)) >>"
            });

        PdfAAttempt result = PdfDocument.Load(new MemoryStream(source)).TryConvertToPdfA(new PdfAExportOptions { Profile = profile });

        Assert.True(result.Succeeded, string.Join(Environment.NewLine, result.Report.Violations));
        IReadOnlyList<PdfAConversionChange> changes = result.Report.Changes;
        Assert.Contains(changes, change => change.Kind == PdfAConversionChangeKind.ActionRemoved && change.Location == "catalog open action");
        Assert.Contains(changes, change => change.Kind == PdfAConversionChangeKind.ActionRemoved && change.Location == "catalog names");
        Assert.Contains(changes, change => change.Kind == PdfAConversionChangeKind.AnnotationRemoved && change.ObjectNumber == 6);
        Assert.Contains(changes, change => change.Kind == PdfAConversionChangeKind.AnnotationFlagsUpdated && change.ObjectNumber == 5);
        Assert.Contains(changes, change => change.Kind == PdfAConversionChangeKind.StreamReencoded && change.ObjectNumber == 4);
        Assert.Contains(changes, change => change.Kind == PdfAConversionChangeKind.OutputIntentAdded);
        Assert.Contains(changes, change => change.Kind == PdfAConversionChangeKind.MetadataReplaced);
        Assert.True(result.Report.HasLoss);

        byte[] converted = result.ToBytes();
        PdfReadDocument output = PdfReadDocument.Open(converted);
        PdfDictionary catalog = output.CatalogDictionary!;
        Assert.False(catalog.Items.ContainsKey("OpenAction"));
        Assert.False(catalog.Items.ContainsKey("AA"));
        Assert.False(catalog.Items.ContainsKey("NeedsRendering"));
        Assert.StartsWith(flavour[0] == '1' ? "%PDF-1.4" : "%PDF-1.7", Encoding.ASCII.GetString(converted, 0, 8), StringComparison.Ordinal);
        PdfDocumentInfo info = PdfInspector.Inspect(converted);
        Assert.True(info.HasOutputIntents);
        Assert.Equal(flavour[0] - '0', info.XmpMetadata!.PdfAPart);
        PdfDictionary page = output.Pages[0].PageDictionary;
        Assert.False(page.Items.ContainsKey("AA"));
        var annotations = (PdfArray)PdfObjectLookup.Resolve(output.Objects, page.Items["Annots"])!;
        PdfDictionary link = Assert.IsType<PdfDictionary>(PdfObjectLookup.Resolve(output.Objects, Assert.Single(annotations.Items)));
        Assert.Equal(4D, ((PdfNumber)link.Items["F"]).Value);
        Assert.False(link.Items.ContainsKey("A"));
        Assert.DoesNotContain("LZWDecode", Encoding.ASCII.GetString(converted), StringComparison.Ordinal);

        AssertRendersSame(source, converted);
        AssertVeraPdfPasses(converted, flavour);
    }

    [Theory]
    [InlineData(PdfComplianceProfile.PdfA1B, "1b")]
    [InlineData(PdfComplianceProfile.PdfA2B, "2b")]
    [InlineData(PdfComplianceProfile.PdfA3U, "3u")]
    public void ConvertToPdfA_EmbedsAnInstalledSubstituteForAStandardFont(PdfComplianceProfile profile, string flavour) {
        byte[] source = PdfDocument.Create()
            .WithInfo(title: "Quarterly archive", author: "Records team")
            .H1("Quarterly archive")
            .Paragraph(paragraph => paragraph.AddText("Retained as PDF/A; every glyph keeps its width."))
            .ToBytes();

        PdfAAttempt result = PdfDocument.Load(new MemoryStream(source)).TryConvertToPdfA(new PdfAExportOptions { Profile = profile });

        if (!HasHelveticaSubstitute()) {
            Assert.False(result.Succeeded);
            Assert.All(result.Report.Violations, violation => Assert.Equal(PdfAConversionRefusalReason.FontNotEmbeddable, violation.Reason));
            return;
        }
        Assert.True(result.Succeeded, string.Join(Environment.NewLine, result.Report.Violations));
        Assert.Contains(result.Report.Changes, change => change.Kind == PdfAConversionChangeKind.FontEmbedded);
        if (profile == PdfComplianceProfile.PdfA3U) {
            Assert.Contains(result.Report.Changes, change => change.Kind == PdfAConversionChangeKind.ToUnicodeAdded);
        }
        byte[] converted = result.ToBytes();
        PdfReadDocument output = PdfReadDocument.Open(converted);
        foreach (PdfIndirectObject indirect in output.Objects.Values) {
            if (indirect.Value is PdfDictionary dictionary && dictionary.Get<PdfName>("Type")?.Name == "Font") {
                PdfDictionary descriptor = Assert.IsType<PdfDictionary>(PdfObjectLookup.Resolve(output.Objects, dictionary.Items["FontDescriptor"]));
                Assert.True(descriptor.Items.ContainsKey("FontFile2"));
            }
        }
        Assert.Equal("Quarterly archive", result.RequireValue().Properties.Title);

        AssertRendersSame(source, converted);
        AssertVeraPdfPasses(converted, flavour);
    }

    [Theory]
    [InlineData("/ca 1 /BM /Normal", "/ON [5 0 R]", null)]
    [InlineData("/ca 0.5", "/ON [5 0 R]", "graphics state GS1")]
    [InlineData("/BM /Multiply", "/ON [5 0 R]", "graphics state GS1")]
    [InlineData("/ca 1", "/OFF [5 0 R]", "catalog")]
    [InlineData("/ca 1", "/ON [5 0 R] /AS [<< /Event /View /Category [/View] /OCGs [5 0 R] >>]", "catalog")]
    public void ConvertToPdfA_WritesPdfA1OnlyWhenThePageNeedsNoTransparencyOrHiddenLayer(string state, string layers, string? refusedAt) {
        byte[] source = RawPdf.Build(
            content: "/OC /L1 BDC /GS1 gs 1 0 0 rg 20 20 80 80 re f EMC\n",
            resources: "/ExtGState << /GS1 << /Type /ExtGState " + state + " >> >> /Properties << /L1 5 0 R >>",
            pageEntries: "/Group << /S /Transparency /CS /DeviceRGB >>",
            catalogEntries: "/OCProperties << /OCGs [5 0 R] /D << " + layers + " >> >>",
            extraObjects: new[] { "<< /Type /OCG /Name (Layer) /Usage << /View << /ViewState /OFF >> >> >>" });

        PdfAAttempt result = PdfDocument.Load(new MemoryStream(source)).TryConvertToPdfA(new PdfAExportOptions { Profile = PdfComplianceProfile.PdfA1B });

        if (refusedAt != null) {
            Assert.False(result.Succeeded);
            Assert.Contains(result.Report.Violations, violation => violation.Location.Contains(refusedAt, StringComparison.Ordinal));
            return;
        }
        Assert.True(result.Succeeded, string.Join(Environment.NewLine, result.Report.Violations));
        byte[] converted = result.ToBytes();
        AssertRendersSame(source, converted);
        AssertVeraPdfPasses(converted, "1b");
    }

    // Without its layers a membership would show what it hides, or hide what it shows.
    [Theory]
    [InlineData("page", "AllOff")]
    [InlineData("page", "AnyOn")]
    [InlineData("form", "AllOff")]
    [InlineData("content", "AllOff")]
    public void ConvertToPdfA_RefusesPdfA1WhenContentDependsOnALayerMembership(string place, string policy) {
        string membership = "<< /Type /OCMD /OCGs [5 0 R] /P /" + policy + " >>";
        const string marked = "/OC /M1 BDC 1 0 0 rg 20 20 80 80 re f EMC\n";
        string properties = "/Properties << /M1 " + membership + " >>";
        byte[] source = RawPdf.Build(
            content: place switch { "page" => marked, "form" => "/Fm1 Do\n", _ => marked.Replace("/M1", membership) },
            resources: place switch { "page" => properties, "form" => "/XObject << /Fm1 6 0 R >>", _ => string.Empty },
            catalogEntries: "/OCProperties << /OCGs [5 0 R] /D << /ON [5 0 R] >> >>",
            extraObjects: new[] {
                "<< /Type /OCG /Name (Layer) >>",
                RawPdf.Stream("/Type /XObject /Subtype /Form /BBox [0 0 200 200] /Resources << " + properties + " >>", marked)
            });

        PdfAAttempt result = PdfDocument.Load(new MemoryStream(source)).TryConvertToPdfA(new PdfAExportOptions { Profile = PdfComplianceProfile.PdfA1B });

        Assert.False(result.Succeeded);
        Assert.Contains("OCMD", Assert.Single(result.Report.Violations).Message, StringComparison.Ordinal);
    }

    // Only PDF/A-1 limits arrays, to 8191 items. Numbers alone and mixed text operands are read differently.
    [Theory]
    [InlineData("1 ", "] 0 d 0 0 10 10 re f\n", 8192, true)]
    [InlineData("1 ", "] 0 d 0 0 10 10 re f\n", 8191, false)]
    [InlineData("(A) ", "] TJ\n", 8192, true)]
    [InlineData("(A) ", "] TJ\n", 8191, false)]
    public void CheckingPdfA1LimitsTheLengthOfArraysInPageContent(string item, string end, int count, bool reported) {
        PdfReadDocument document = PdfReadDocument.Open(RawPdf.Build("[" + string.Concat(Enumerable.Repeat(item, count)) + end));
        bool Reports(PdfComplianceProfile profile) => PdfAConverter.Check(document, profile, CancellationToken.None)
            .Any(static violation => violation.Contains("implementation limits", StringComparison.Ordinal));

        Assert.Equal(reported, Reports(PdfComplianceProfile.PdfA1B));
        Assert.False(Reports(PdfComplianceProfile.PdfA2B));
    }

    // PDF 1.4 allows longer strings than the later parts do.
    [Theory]
    [InlineData(32768, false, true)]
    [InlineData(65536, true, true)]
    public void CheckingPdfA1AppliesItsOwnStringLimit(int length, bool reportedByPart1, bool reportedByPart2) {
        PdfReadDocument document = PdfReadDocument.Open(RawPdf.Build("/Span << /ActualText (" + new string('A', length) + ") >> BDC EMC [(" + new string('A', length) + ")] TJ\n",
            catalogEntries: "/PieceInfo << /App (" + new string('A', length) + ") >>"));
        int Reports(PdfComplianceProfile profile) => PdfAConverter.Check(document, profile, CancellationToken.None)
            .Count(static violation => violation.Contains("implementation limits", StringComparison.Ordinal));

        Assert.Equal(reportedByPart1 ? 2 : 0, Reports(PdfComplianceProfile.PdfA1B));
        Assert.Equal(reportedByPart2 ? 2 : 0, Reports(PdfComplianceProfile.PdfA2B));
    }

    [Fact]
    public void CheckingPdfA1ListsASymbolicTrueTypeProgramFiledAsOpenType() {
        PdfReadDocument document = PdfReadDocument.Open(RawPdf.Build("BT /F1 24 Tf 20 100 Td (A) Tj ET\n", resources: "/Font << /F1 5 0 R >>",
            extraObjects: new[] {
                "<< /Type /Font /Subtype /TrueType /BaseFont /Embedded /FirstChar 65 /LastChar 65 /Widths [578.613] /FontDescriptor 6 0 R >>",
                "<< /Type /FontDescriptor /FontName /Embedded /Flags 4 /FontBBox [-500 -300 1300 1000] /ItalicAngle 0 /Ascent 950 /Descent -250 /CapHeight 640 /StemV 80 /FontFile3 7 0 R >>",
                RawPdf.Stream("/Subtype /OpenType", RawPdf.Latin1(TrueTypeWithoutUnicodeCmap()))
            }));

        IReadOnlyList<string> violations = PdfAConverter.Check(document, PdfComplianceProfile.PdfA1B, CancellationToken.None);

        Assert.Contains(violations, static violation => violation.Contains("symbol character map", StringComparison.Ordinal));
    }

    [Fact]
    public void ConvertToPdfA_RemovesATranslucentHiddenAnnotationForPdfA1() {
        byte[] source = RawPdf.Build("0 g 0 0 10 10 re f\n", pageEntries: "/Annots [5 0 R]",
            extraObjects: new[] { "<< /Type /Annot /Subtype /Square /Rect [40 40 160 120] /C [0 0 1] /F 2 /CA 0.5 >>" });

        PdfAAttempt result = PdfDocument.Load(new MemoryStream(source)).TryConvertToPdfA(new PdfAExportOptions { Profile = PdfComplianceProfile.PdfA1B });

        Assert.True(result.Succeeded, string.Join(Environment.NewLine, result.Report.Violations));
        Assert.Contains(result.Report.Changes, change => change.Kind == PdfAConversionChangeKind.AnnotationRemoved);
        AssertRendersSame(source, result.ToBytes());
    }

    // The check builds the appearance that the button lacks, to see whether one is possible.
    [Fact]
    public void CheckingPdfA1LeavesTheOpenDocumentAlone() {
        PdfReadDocument document = PdfReadDocument.Open(RawPdf.Build("0 g 0 0 10 10 re f\n", pageEntries: "/Annots [5 0 R]",
            catalogEntries: "/AcroForm << /Fields [5 0 R] >>",
            extraObjects: new[] {
                "<< /Type /Annot /Subtype /Widget /FT /Btn /T (Agree) /Rect [10 100 50 120] /MK << /BC [0 0 1] >> >>"
            }));
        var annotation = (PdfDictionary)document.Objects[5].Value;
        string[] Keys() => annotation.Items.Keys.OrderBy(static key => key, StringComparer.Ordinal).ToArray();
        int objects = document.Objects.Count;
        string[] keys = Keys();

        Assert.NotEmpty(PdfAConverter.Check(document, PdfComplianceProfile.PdfA1B, CancellationToken.None));

        Assert.Equal(objects, document.Objects.Count);
        Assert.Equal(keys, Keys());
    }

    // An opaque group draws the same without its group unless the group converts the colours painted in it.
    [Theory]
    [InlineData("", "1 0 0 rg", null, true)]
    [InlineData("/CS /DeviceRGB", "1 0 0 rg", null, true)]
    [InlineData("/CS /DeviceGray", "0.5 g", null, true)]
    [InlineData("/CS /DeviceGray", "1 0 0 rg", null, false)]
    [InlineData("/CS /DeviceCMYK", "1 0 0 rg", null, false)]
    [InlineData("/CS [/ICCBased 6 0 R]", "1 0 0 rg", true, true)]
    [InlineData("/CS [/ICCBased 6 0 R]", "1 0 0 rg", false, false)]
    public void ConvertToPdfA_RemovesAnOpaqueGroupForPdfA1OnlyWhenItsColorsStay(string space, string color, bool? srgbProfile, bool converts) {
        byte[] profile = srgbProfile == false ? IccLutTestProfiles.CreateRgbLut16() : PdfIccProfiles.SrgbIec6196621;
        byte[] source = RawPdf.Build("/Fm1 Do\n", resources: "/XObject << /Fm1 5 0 R >>", extraObjects: new[] {
            RawPdf.Stream("/Type /XObject /Subtype /Form /BBox [0 0 200 200] /Group << /S /Transparency " + space + " >>", color + " 20 20 80 80 re f"),
            RawPdf.Stream("/N 3 /Filter /ASCIIHexDecode", BitConverter.ToString(profile).Replace("-", string.Empty) + ">")
        });

        PdfAAttempt result = PdfDocument.Load(new MemoryStream(source)).TryConvertToPdfA(new PdfAExportOptions { Profile = PdfComplianceProfile.PdfA1B });

        Assert.Equal(converts, result.Succeeded);
        if (converts) AssertRendersSame(source, result.ToBytes());
        else Assert.Contains("colour space", Assert.Single(result.Report.Violations).Message, StringComparison.Ordinal);
    }

    // Structure elements may be written directly into their parent's K array instead of as objects of their own.
    [Theory]
    [InlineData("/S /P /Lang (en-US)", 0)]
    [InlineData("/S /Unmapped /Lang (en-US)", 1)]
    [InlineData("/S /P /Lang (en_US)", 1)]
    public void CheckingPdfA1AReadsDirectStructureElements(string element, int expected) {
        PdfReadDocument document = PdfReadDocument.Open(RawPdf.Build("0 g",
            catalogEntries: "/MarkInfo << /Marked true >> /StructTreeRoot 5 0 R",
            extraObjects: new[] { "<< /Type /StructTreeRoot /K [<< " + element + " >>] >>" }));

        Assert.Equal(expected, PdfAConverter.Check(document, PdfComplianceProfile.PdfA1A, CancellationToken.None)
            .Count(static violation => violation.Contains("structure type", StringComparison.Ordinal) || violation.Contains("The language", StringComparison.Ordinal)));
    }

    // Valid files of other producers, also with metadata on a page, which PDF/A-1 allows.
    [Theory]
    [InlineData("openpreserve-pdfa1b-text.pdf")]
    [InlineData("verapdf-devicen-content.pdf")]
    [InlineData("verapdf-iccbased-content.pdf")]
    public void CheckingPdfA1AcceptsValidFilesWithMetadataOnAPage(string name) {
        PdfReadDocument document = PdfReadDocument.Open(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Pdf", "Fixtures", "Interoperability", name)));
        Assert.Empty(PdfAConverter.Check(document, PdfComplianceProfile.PdfA1B, CancellationToken.None));
        PdfDictionary page = document.Objects.Values.Select(static entry => entry.Value).OfType<PdfDictionary>()
            .First(static dictionary => dictionary.Get<PdfName>("Type")?.Name == "Page");
        page.Items["Metadata"] = document.CatalogDictionary!.Items["Metadata"];

        Assert.Empty(PdfAConverter.Check(document, PdfComplianceProfile.PdfA1B, CancellationToken.None));
    }

    // PDF/A-1 has no rule about these, although a conversion removes them.
    [Theory]
    [InlineData("<x:xmpmeta xmlns:x='adobe:ns:meta/'><rdf:RDF xmlns:rdf='http://www.w3.org/1999/02/22-rdf-syntax-ns#'/></x:xmpmeta>", true)]
    [InlineData("3C7264663A52444620786D6C6E733A7264663D27687474703A2F2F7777772E77332E6F72672F313939392F30322F32322D7264662D73796E7461782D6E7323272F3E>", true, "ASCIIHexDecode")]
    [InlineData("<foo/>", false)]
    [InlineData("<x:xmpmeta", false)]
    public void CheckingPdfA1AcceptsWhatOnlyLaterPartsForbid(string packet, bool accepted, string? filter = null) {
        PdfReadDocument document = PdfReadDocument.Open(PdfDocument.Load(new MemoryStream(RawPdf.Build("/GS1 gs 0 g 0 0 10 10 re f\n",
                resources: "/ExtGState << /GS1 << /Type /ExtGState /ca 1 >> >>")))
            .TryConvertToPdfA(new PdfAExportOptions { Profile = PdfComplianceProfile.PdfA1B }).ToBytes());
        PdfDictionary page = Assert.Single(document.Objects.Values.Select(static entry => entry.Value).OfType<PdfDictionary>(),
            static dictionary => dictionary.Get<PdfName>("Type")?.Name == "Page");
        var resources = (PdfDictionary)PdfObjectLookup.Resolve(document.Objects, page.Items["Resources"])!;
        var states = (PdfDictionary)PdfObjectLookup.Resolve(document.Objects, resources.Items["ExtGState"])!;
        ((PdfDictionary)PdfObjectLookup.Resolve(document.Objects, states.Items["GS1"])!).Items["HT"] = new PdfDictionary();
        document.CatalogDictionary!.Items["Perms"] = new PdfDictionary();
        document.CatalogDictionary!.Items["Requirements"] = new PdfArray();
        var form = new PdfDictionary();
        form.Items["Fields"] = new PdfArray();
        form.Items["XFA"] = new PdfArray();
        document.CatalogDictionary!.Items["AcroForm"] = form;
        page.Items["PresSteps"] = new PdfDictionary();
        var dictionary = new PdfDictionary();
        dictionary.Items["Type"] = new PdfName("Metadata");
        dictionary.Items["Subtype"] = new PdfName("XML");
        if (filter is not null) dictionary.Items["Filter"] = new PdfName(filter);
        page.Items["Metadata"] = new PdfStream(dictionary, Encoding.UTF8.GetBytes(packet));

        Assert.Equal(accepted ? 0 : 1, PdfAConverter.Check(document, PdfComplianceProfile.PdfA1B, CancellationToken.None).Count);
    }

    // Other producers choose their own prefix and write the identification as attributes.
    [Theory]
    [InlineData("1", true)]
    [InlineData("2", false)]
    public void CheckingPdfA1ReadsTheIdentificationInAnyRdfForm(string part, bool identified) {
        PdfReadDocument document = PdfReadDocument.Open(PdfDocument.Load(new MemoryStream(RawPdf.Build("0 g 0 0 10 10 re f\n")))
            .TryConvertToPdfA(new PdfAExportOptions { Profile = PdfComplianceProfile.PdfA1B }).ToBytes());
        Assert.Empty(PdfAConverter.Check(document, PdfComplianceProfile.PdfA1B, CancellationToken.None));
        KeyValuePair<int, PdfIndirectObject> metadata = Assert.Single(document.Objects,
            static entry => entry.Value.Value is PdfStream stream && stream.Dictionary.Get<PdfName>("Type")?.Name == "Metadata");
        var packet = (PdfStream)metadata.Value.Value;
        string xml = Encoding.UTF8.GetString(packet.Data);
        string rewritten = System.Text.RegularExpressions.Regex.Replace(xml, "<pdfaid:(part|conformance)>[^<]*</pdfaid:\\1>", string.Empty)
            .Replace("</rdf:RDF>", "<rdf:Description rdf:about=\"\" xmlns:id=\"http://www.aiim.org/pdfa/ns/id/\" id:part=\"" + part + "\" id:conformance=\"B\"/></rdf:RDF>");
        document.Objects[metadata.Key] = new PdfIndirectObject(metadata.Key, metadata.Value.Generation, new PdfStream(packet.Dictionary, Encoding.UTF8.GetBytes(rewritten)));

        IReadOnlyList<string> violations = PdfAConverter.Check(document, PdfComplianceProfile.PdfA1B, CancellationToken.None);

        Assert.Equal(identified, violations.Count == 0);
    }

    // The symbolic font may keep one character map only, while the other font selects its glyph through the Macintosh one.
    [Fact]
    public void ConvertToPdfA_KeepsTheCharacterMapsOfAProgramThatANonsymbolicFontShares() {
        string Font(int descriptor, string encoding) => "<< /Type /Font /Subtype /TrueType /BaseFont /Shared /FirstChar 65 /LastChar 65 /Widths [578.613] " +
            encoding + " /FontDescriptor " + descriptor + " 0 R >>";
        string Descriptor(int flags) => "<< /Type /FontDescriptor /FontName /Shared /Flags " + flags +
            " /FontBBox [-500 -300 1300 1000] /ItalicAngle 0 /Ascent 950 /Descent -250 /CapHeight 640 /StemV 80 /FontFile2 9 0 R >>";
        byte[] source = RawPdf.Build("BT /F1 24 Tf 20 100 Td (A) Tj /F2 24 Tf 40 0 Td (A) Tj ET\n", resources: "/Font << /F1 5 0 R /F2 6 0 R >>",
            extraObjects: new[] {
                Font(7, string.Empty), Font(8, "/Encoding /MacRomanEncoding"), Descriptor(4), Descriptor(32),
                RawPdf.Stream(string.Empty, RawPdf.Latin1(TrueTypeWithoutUnicodeCmap()))
            });

        PdfAAttempt result = PdfDocument.Load(new MemoryStream(source)).TryConvertToPdfA(new PdfAExportOptions { Profile = PdfComplianceProfile.PdfA1B });

        Assert.True(result.Succeeded, string.Join(Environment.NewLine, result.Report.Violations));
        PdfReadDocument output = PdfReadDocument.Open(result.ToBytes());
        int[] maps = output.Objects.Values.Select(static entry => entry.Value).OfType<PdfDictionary>()
            .Where(static dictionary => dictionary.Items.ContainsKey("FontFile2"))
            .Select(dictionary => {
                var program = Assert.IsType<PdfStream>(PdfObjectLookup.Resolve(output.Objects, dictionary.Items["FontFile2"]));
                byte[] font = OfficeIMO.Pdf.Filters.StreamDecoder.Decode(program.Dictionary, program.Data);
                return font[FindTable(font, "cmap", out _) + 3];
            }).Select(static count => (int)count).OrderBy(static count => count).ToArray();
        Assert.Equal(2, maps.Length);
        Assert.Equal(1, maps[0]);
        Assert.True(maps[1] > 1, "The nonsymbolic font lost its character maps.");
        AssertRendersSame(source, result.ToBytes());
        AssertVeraPdfPasses(result.ToBytes(), "1b");
    }

    [Fact]
    public void ConvertToPdfA_KeepsCourierWidthsWhenPdfA1NeedsASymbolicSubstitute() {
        byte[] font = File.ReadAllBytes(PdfComplianceTestFonts.FindBundledTrueTypeFont()!);
        int metrics = FindTable(font, "hmtx", out _), header = FindTable(font, "hhea", out _);
        int units = FindTable(font, "head", out _) + 18;
        int advance = (int)Math.Round(0.6D * (font[units] << 8 | font[units + 1]));
        for (int glyph = 0, count = font[header + 34] << 8 | font[header + 35]; glyph < count; glyph++) {
            font[metrics + glyph * 4] = (byte)(advance >> 8);
            font[metrics + glyph * 4 + 1] = (byte)advance;
        }
        // Symbol also names a glyph "one", which is 500 units wide there.
        byte[] source = RawPdf.Build("BT /F1 24 Tf 20 100 Td (A) Tj ET\n", resources: "/Font << /F1 5 0 R >>",
            extraObjects: new[] { "<< /Type /Font /Subtype /Type1 /BaseFont /Courier /Encoding << /Type /Encoding /Differences [65 /one] >> >>" });

        PdfAAttempt result = PdfDocument.Load(new MemoryStream(source)).TryConvertToPdfA(new PdfAExportOptions {
            Profile = PdfComplianceProfile.PdfA1B, FontSubstitution = PdfAFontSubstitution.Supplied(new PdfEmbeddedFontFamily("Courier New", font))
        });

        Assert.True(result.Succeeded, string.Join(Environment.NewLine, result.Report.Violations));
        PdfReadDocument output = PdfReadDocument.Open(result.ToBytes());
        PdfDictionary written = Assert.Single(output.Objects.Values.Select(static entry => entry.Value).OfType<PdfDictionary>(),
            static dictionary => dictionary.Get<PdfName>("Type")?.Name == "Font");
        var widths = Assert.IsType<PdfArray>(PdfObjectLookup.Resolve(output.Objects, written.Items["Widths"]));
        int first = (int)written.Get<PdfNumber>("FirstChar")!.Value;
        Assert.Equal(600D, ((PdfNumber)widths.Items[65 - first]).Value, 3);
        AssertVeraPdfPasses(result.ToBytes(), "1b");
    }

    [Fact]
    public void ConvertToPdfA_StoresTheAppearanceViewersDrawForAnnotationsWithoutOne() {
        byte[] source = RawPdf.Build("0 g 0 0 10 10 re f\n", pageEntries: "/Annots [5 0 R]",
            extraObjects: new[] { "<< /Type /Annot /Subtype /Square /Rect [40 40 160 120] /C [0 0 1] /Border [0 0 3] >>" });

        PdfAAttempt result = PdfDocument.Load(new MemoryStream(source)).TryConvertToPdfA();

        Assert.True(result.Succeeded, string.Join(Environment.NewLine, result.Report.Violations));
        Assert.Contains(result.Report.Changes, change => change.Kind == PdfAConversionChangeKind.AnnotationAppearanceUpdated && change.ObjectNumber == 5);
        Assert.Contains(result.Report.Changes, change => change.Kind == PdfAConversionChangeKind.AnnotationFlagsUpdated && change.ObjectNumber == 5);
        AssertRendersSame(source, result.ToBytes());
        AssertVeraPdfPasses(result.ToBytes(), "2b");
    }

    [Fact]
    public void ConvertToPdfA_RemovesEncryptionOnlyWithTheOwnerPassword() {
        byte[] plain = RawPdf.Build("0 g 20 20 50 50 re f\n");
        byte[] encrypted = PdfDocument.Load(new MemoryStream(plain)).Security
            .Encrypt(PdfStandardEncryptionOptions.ForPermissions("owner", PdfStandardPermissions.Print)).Pdf;

        PdfAAttempt refused = PdfDocument.Load(new MemoryStream(encrypted)).TryConvertToPdfA();
        PdfAAttempt converted = PdfDocument.Load(new MemoryStream(encrypted), new PdfLoadOptions { Password = "owner" }).TryConvertToPdfA();

        Assert.Equal(PdfAConversionRefusalReason.EncryptionNotAuthorized, Assert.Single(refused.Report.Violations).Reason);
        Assert.True(converted.Succeeded, string.Join(Environment.NewLine, converted.Report.Violations));
        Assert.Equal(PdfAConversionChangeKind.EncryptionRemoved, converted.Report.Changes[0].Kind);
        Assert.False(PdfInspector.Probe(converted.ToBytes()).HasEncryption);
        AssertVeraPdfPasses(converted.ToBytes(), "2b");
    }

    [Fact]
    public void ConvertToPdfA_KeepsAttachmentsForPdfA3AndRemovesThemForPdfA2() {
        byte[] source = RawPdf.Build(
            "0 g 20 20 50 50 re f\n",
            catalogEntries: "/Names << /EmbeddedFiles << /Names [(data.xml) 5 0 R] >> >>",
            extraObjects: new[] {
                "<< /Type /Filespec /F (data.xml) /EF << /F 6 0 R >> >>",
                RawPdf.Stream("/Type /EmbeddedFile", "<data/>")
            });

        PdfAAttempt archive3 = PdfDocument.Load(new MemoryStream(source)).TryConvertToPdfA(new PdfAExportOptions { Profile = PdfComplianceProfile.PdfA3B });
        PdfAAttempt archive2 = PdfDocument.Load(new MemoryStream(source)).TryConvertToPdfA(new PdfAExportOptions { Profile = PdfComplianceProfile.PdfA2B });

        Assert.True(archive3.Succeeded, string.Join(Environment.NewLine, archive3.Report.Violations));
        Assert.Single(archive3.RequireValue().Attachments.Extract());
        Assert.Contains(archive3.Report.Changes, change => change.Kind == PdfAConversionChangeKind.EmbeddedFileUpdated && change.ObjectNumber == 5);
        Assert.True(archive2.Succeeded, string.Join(Environment.NewLine, archive2.Report.Violations));
        Assert.Empty(archive2.RequireValue().Attachments.Extract());
        Assert.Contains(archive2.Report.Changes, change => change.Kind == PdfAConversionChangeKind.EmbeddedFileRemoved && change.LossKind == OfficeIMO.OfficeConversionLossKind.Omission);
        AssertVeraPdfPasses(archive3.ToBytes(), "3b");
        AssertVeraPdfPasses(archive2.ToBytes(), "2b");
    }

    [Theory]
    [InlineData(PdfComplianceProfile.PdfA4, "4")]
    [InlineData(PdfComplianceProfile.PdfA4F, "4f")]
    public void ConvertToPdfA_WritesPdfA4AsPdf20WithXmpAuthoritativeMetadataAndItsActionRules(PdfComplianceProfile profile, string flavour) {
        byte[] source = RawPdf.Build(
            content: "0 g 20 20 80 80 re f\n",
            pageEntries: "/Annots [5 0 R] /AA << /O 7 0 R >>",
            catalogEntries: "/Version /1.7 /OpenAction 6 0 R /AA << /WC 6 0 R >> /Requirements [<< /Type /Requirement /S /EnableJavaScripts >>] " +
                "/Names << /EmbeddedFiles << /Names [(data.xml) 9 0 R] >> >>",
            trailerEntries: "/Info 8 0 R",
            extraObjects: new[] {
                "<< /Type /Annot /Subtype /Link /Rect [20 20 100 100] /Border [0 0 0] /A 7 0 R >>",
                "<< /S /JavaScript /JS (app.alert\\('x'\\)) >>",
                "<< /S /Launch /F (calc.exe) >>",
                "<< /Title (Quarterly archive) /Author (Records team) /CreationDate (D:20240102030405Z) >>",
                "<< /Type /Filespec /F (data.xml) /EF << /F 10 0 R >> >>",
                RawPdf.Stream("/Type /EmbeddedFile", "<data/>")
            });

        PdfAAttempt result = PdfDocument.Load(new MemoryStream(source)).TryConvertToPdfA(new PdfAExportOptions { Profile = profile });

        Assert.True(result.Succeeded, string.Join(Environment.NewLine, result.Report.Violations));
        Assert.Equal(profile == PdfComplianceProfile.PdfA4 ? "PDF/A-4" : "PDF/A-4f", result.Report.Target);
        Assert.Contains(result.Report.Changes, change => change.Kind == PdfAConversionChangeKind.DocumentInfoUpdated && change.ObjectNumber == 8);
        Assert.Contains(result.Report.Changes, change => change.Kind == PdfAConversionChangeKind.ActionRemoved && change.ObjectNumber == 7);
        byte[] converted = result.ToBytes();
        Assert.StartsWith("%PDF-2.0", Encoding.ASCII.GetString(converted, 0, 8), StringComparison.Ordinal);
        PdfReadDocument output = PdfReadDocument.Open(converted);
        Assert.Null(output.Security.InfoObjectNumber);
        PdfDictionary catalog = output.CatalogDictionary!;
        Assert.False(catalog.Items.ContainsKey("Version"));
        Assert.False(catalog.Items.ContainsKey("Requirements"));
        Assert.False(catalog.Items.ContainsKey("AA"));
        // PDF/A-4 permits JavaScript actions; only the triggers and action types it forbids are removed.
        Assert.True(catalog.Items.ContainsKey("OpenAction"));
        Assert.False(output.Pages[0].PageDictionary.Items.ContainsKey("AA"));
        var link = (PdfDictionary)PdfObjectLookup.Resolve(output.Objects, ((PdfArray)PdfObjectLookup.Resolve(output.Objects, output.Pages[0].PageDictionary.Items["Annots"])!).Items[0])!;
        Assert.False(link.Items.ContainsKey("A"));
        string xmp = Encoding.UTF8.GetString(((PdfStream)PdfObjectLookup.Resolve(output.Objects, catalog.Items["Metadata"])!).Data);
        Assert.Contains("<pdfaid:part>4</pdfaid:part>", xmp, StringComparison.Ordinal);
        Assert.Contains("<pdfaid:rev>2020</pdfaid:rev>", xmp, StringComparison.Ordinal);
        Assert.Contains("Quarterly archive", xmp, StringComparison.Ordinal);
        if (profile == PdfComplianceProfile.PdfA4F) {
            Assert.Contains("<pdfaid:conformance>F</pdfaid:conformance>", xmp, StringComparison.Ordinal);
            Assert.Single(result.RequireValue().Attachments.Extract());
        } else {
            Assert.DoesNotContain("pdfaid:conformance", xmp, StringComparison.Ordinal);
            Assert.Empty(result.RequireValue().Attachments.Extract());
            Assert.Contains(result.Report.Changes, change => change.Kind == PdfAConversionChangeKind.EmbeddedFileRemoved);
        }

        AssertRendersSame(source, converted);
        AssertVeraPdfPasses(converted, flavour);
    }

    [Fact]
    public void ConvertToPdfA_KeepsOnlyModDateInTheInfoDictionaryWhenPieceInfoNeedsItForPdfA4() {
        byte[] source = RawPdf.Build("0 g 20 20 50 50 re f\n",
            catalogEntries: "/PieceInfo << /Producer.App << /LastModified (D:20240102030405Z) /Private << /Data 1 >> >> >>",
            trailerEntries: "/Info 5 0 R",
            extraObjects: new[] { "<< /Title (Kept in XMP) /ModDate (D:20240102030405Z) >>" });

        PdfAAttempt result = PdfDocument.Load(new MemoryStream(source)).TryConvertToPdfA(new PdfAExportOptions { Profile = PdfComplianceProfile.PdfA4 });

        Assert.True(result.Succeeded, string.Join(Environment.NewLine, result.Report.Violations));
        PdfReadDocument output = PdfReadDocument.Open(result.ToBytes());
        PdfDictionary info = Assert.IsType<PdfDictionary>(output.Objects[output.Security.InfoObjectNumber!.Value].Value);
        Assert.Equal("ModDate", Assert.Single(info.Items.Keys));
        AssertVeraPdfPasses(result.ToBytes(), "4");
    }

    [Fact]
    public void ConvertToPdfA_ListsAnnotationOnlyAttachmentsInTheEmbeddedFilesTreeForPdfA4F() {
        byte[] source = RawPdf.Build("0 g 20 20 50 50 re f\n",
            pageEntries: "/Annots [5 0 R]",
            extraObjects: new[] {
                "<< /Type /Annot /Subtype /FileAttachment /Rect [120 120 140 140] /F 4 /FS 6 0 R /AP << /N 8 0 R >> >>",
                "<< /Type /Filespec /F (notes.txt) /UF (notes.txt) /EF << /F 7 0 R >> >>",
                RawPdf.Stream("/Type /EmbeddedFile /Subtype /text#2Fplain", "archived notes"),
                RawPdf.Stream("/Type /XObject /Subtype /Form /BBox [0 0 20 20]", "0 0 1 rg 0 0 20 20 re f")
            });

        PdfAAttempt archive4f = PdfDocument.Load(new MemoryStream(source)).TryConvertToPdfA(new PdfAExportOptions { Profile = PdfComplianceProfile.PdfA4F });
        PdfAAttempt archive4 = PdfDocument.Load(new MemoryStream(source)).TryConvertToPdfA(new PdfAExportOptions { Profile = PdfComplianceProfile.PdfA4 });

        Assert.True(archive4f.Succeeded, string.Join(Environment.NewLine, archive4f.Report.Violations));
        Assert.Contains(archive4f.Report.Changes, change => change.Kind == PdfAConversionChangeKind.EmbeddedFileUpdated && change.Location == "catalog names");
        Assert.Single(archive4f.RequireValue().Attachments.Extract());
        AssertRendersSame(source, archive4f.ToBytes());
        AssertVeraPdfPasses(archive4f.ToBytes(), "4f");
        // PDF/A-4 forbids the FileAttachment annotation, and this one draws an icon, so removing it would change the page.
        Assert.Equal(PdfAConversionRefusalReason.ForbiddenAnnotation, Assert.Single(archive4.Report.Violations).Reason);
    }

    [Fact]
    public void ConvertToPdfA_ChecksPageOutputIntentsForPdfA4() {
        byte[] source = RawPdf.Build("0 g 20 20 50 50 re f\n",
            pageEntries: "/OutputIntents [5 0 R]",
            extraObjects: new[] {
                "<< /Type /OutputIntent /S /GTS_PDFA1 /OutputConditionIdentifier (sRGB) /DestOutputProfile 6 0 R /DestOutputProfileRef << /URLs [(http://example.com/srgb.icc)] >> >>",
                RawPdf.Stream("/N 3", RawPdf.Latin1(PdfIccProfiles.SrgbIec6196621))
            });

        PdfAAttempt result = PdfDocument.Load(new MemoryStream(source)).TryConvertToPdfA(new PdfAExportOptions { Profile = PdfComplianceProfile.PdfA4 });

        Assert.True(result.Succeeded, string.Join(Environment.NewLine, result.Report.Violations));
        Assert.Contains(result.Report.Changes, change => change.ObjectNumber == 5 && change.Message.Contains("DestOutputProfileRef", StringComparison.Ordinal));
        AssertVeraPdfPasses(result.ToBytes(), "4");
    }

    [Fact]
    public void ConvertToPdfA_FixesTheEmbeddedFontRulesPdfA4AddsWithoutChangingGlyphs() {
        // The program's Unicode cmap is listed only under the Unicode platform, and ToUnicode maps code 65 to U+0000, which
        // PDF/A-4 forbids, and code 66 to U+FFFD, which it allows.
        byte[] program = TrueTypeWithUnicodePlatformCmapOnly();
        const string toUnicode = "/CIDInit /ProcSet findresource begin 12 dict begin begincmap 1 begincodespacerange <00> <FF> endcodespacerange " +
            "2 beginbfchar <41> <0000> <42> <FFFD> endbfchar endcmap CMapName currentdict /CMap defineresource pop end end";
        byte[] source = RawPdf.Build("BT /F1 24 Tf 20 100 Td (A) Tj ET\n", resources: "/Font << /F1 5 0 R >>",
            extraObjects: new[] {
                "<< /Type /Font /Subtype /TrueType /BaseFont /Carlito /FirstChar 65 /LastChar 65 /Widths [578.613] /Encoding /WinAnsiEncoding " +
                    "/FontDescriptor 6 0 R /ToUnicode 8 0 R >>",
                "<< /Type /FontDescriptor /FontName /Carlito /Flags 32 /FontBBox [-500 -300 1300 1000] /ItalicAngle 0 /Ascent 950 /Descent -250 /CapHeight 640 /StemV 80 /FontFile2 7 0 R >>",
                RawPdf.Stream("/Length1 " + program.Length.ToString(CultureInfo.InvariantCulture), RawPdf.Latin1(program)),
                RawPdf.Stream(string.Empty, toUnicode)
            });

        PdfAAttempt result = PdfDocument.Load(new MemoryStream(source)).TryConvertToPdfA(new PdfAExportOptions { Profile = PdfComplianceProfile.PdfA4 });

        Assert.True(result.Succeeded, string.Join(Environment.NewLine, result.Report.Violations));
        Assert.Contains(result.Report.Changes, change => change.Kind == PdfAConversionChangeKind.FontDescriptorUpdated && change.ObjectNumber == 7);
        Assert.Contains(result.Report.Changes, change => change.Kind == PdfAConversionChangeKind.ToUnicodeAdded && change.LossKind == OfficeIMO.OfficeConversionLossKind.Omission);
        PdfReadDocument output = PdfReadDocument.Open(result.ToBytes());
        var fonts = (PdfDictionary)PdfObjectLookup.Resolve(output.Objects, output.Pages[0].GetFontInspectionResources()!.Items["Font"])!;
        var font = (PdfDictionary)PdfObjectLookup.Resolve(output.Objects, fonts.Items["F1"])!;
        Dictionary<string, string> mappings = ResourceResolver.CreateFontResource("F1", font, output.Objects).CMap!.Mappings
            .ToDictionary(static entry => entry.Key, static entry => entry.Value, StringComparer.OrdinalIgnoreCase);
        Assert.False(mappings.ContainsKey("41"));
        Assert.Equal("\uFFFD", mappings["42"]);
        AssertRendersSame(source, result.ToBytes());
        AssertVeraPdfPasses(result.ToBytes(), "4");
    }

    [Fact]
    public void ConvertToPdfA_ShortensStructureTypeNamesBeyondTheNameLimit() {
        string longType = "Caption" + string.Concat(Enumerable.Repeat(",Caption#20Char", 12));
        byte[] source = RawPdf.Build("0 g 20 20 50 50 re f\n",
            catalogEntries: "/StructTreeRoot 5 0 R /MarkInfo << /Marked true >>",
            extraObjects: new[] {
                "<< /Type /StructTreeRoot /K [6 0 R] /RoleMap << /" + longType + " /P >> >>",
                "<< /Type /StructElem /S /" + longType + " /P 5 0 R >>"
            });

        PdfAAttempt result = PdfDocument.Load(new MemoryStream(source)).TryConvertToPdfA();

        Assert.True(result.Succeeded, string.Join(Environment.NewLine, result.Report.Violations));
        Assert.Contains(result.Report.Changes, change => change.Kind == PdfAConversionChangeKind.StructureUpdated && change.ObjectNumber == 5);
        PdfReadDocument output = PdfReadDocument.Open(result.ToBytes());
        var root = (PdfDictionary)PdfObjectLookup.Resolve(output.Objects, output.CatalogDictionary!.Items["StructTreeRoot"])!;
        var roleMap = (PdfDictionary)PdfObjectLookup.Resolve(output.Objects, root.Items["RoleMap"])!;
        string renamed = Assert.Single(roleMap.Items.Keys);
        Assert.True(Encoding.UTF8.GetByteCount(renamed) <= 127);
        Assert.Equal("P", ((PdfName)roleMap.Items[renamed]).Name);
        var element = (PdfDictionary)PdfObjectLookup.Resolve(output.Objects, ((PdfArray)PdfObjectLookup.Resolve(output.Objects, root.Items["K"])!).Items[0])!;
        Assert.Equal(renamed, ((PdfName)element.Items["S"]).Name);
        AssertVeraPdfPasses(result.ToBytes(), "2b");
    }

    [Fact]
    public void ConvertToPdfA_RejectsPdfA4E() {
        PdfDocument document = PdfDocument.Load(new MemoryStream(RawPdf.Build("0 g 0 0 10 10 re f\n")));

        ArgumentException exception = Assert.Throws<ArgumentException>(() => document.TryConvertToPdfA(new PdfAExportOptions { Profile = PdfComplianceProfile.PdfA4E }));

        Assert.Contains("PDF/A-4e", exception.Message, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(PdfComplianceProfile.PdfA2B, "2b")]
    [InlineData(PdfComplianceProfile.PdfA3U, "3u")]
    [InlineData(PdfComplianceProfile.PdfA4, "4")]
    public void ConvertToPdfA_EmbedsSymbolAndZapfDingbatsSubstitutesByGlyphName(PdfComplianceProfile profile, string flavour) {
        // Symbol draws alpha, beta and, through Differences, summation; ZapfDingbats draws a check mark and a star.
        byte[] source = RawPdf.Build(
            "BT /F1 24 Tf 20 120 Td (ab) Tj (A) Tj ET BT /F2 24 Tf 20 60 Td (34H) Tj ET\n",
            resources: "/Font << /F1 5 0 R /F2 6 0 R >>",
            extraObjects: new[] {
                "<< /Type /Font /Subtype /Type1 /BaseFont /Symbol /Encoding << /Differences [65 /summation] >> >>",
                "<< /Type /Font /Subtype /Type1 /BaseFont /ZapfDingbats >>"
            });

        PdfAAttempt result = PdfDocument.Load(new MemoryStream(source)).TryConvertToPdfA(new PdfAExportOptions { Profile = profile });

        if (!HasSymbolicSubstitutes()) {
            Assert.False(result.Succeeded);
            Assert.All(result.Report.Violations, violation => Assert.Equal(PdfAConversionRefusalReason.FontNotEmbeddable, violation.Reason));
            return;
        }
        Assert.True(result.Succeeded, string.Join(Environment.NewLine, result.Report.Violations));
        Assert.Equal(2, result.Report.Changes.Count(change => change.Kind == PdfAConversionChangeKind.FontEmbedded));
        byte[] converted = result.ToBytes();
        PdfReadDocument output = PdfReadDocument.Open(converted);
        foreach (string name in new[] { "F1", "F2" }) {
            var pageFonts = (PdfDictionary)PdfObjectLookup.Resolve(output.Objects, output.Pages[0].GetFontInspectionResources()!.Items["Font"])!;
            var font = (PdfDictionary)PdfObjectLookup.Resolve(output.Objects, pageFonts.Items[name])!;
            Assert.Equal("TrueType", font.Get<PdfName>("Subtype")!.Name);
            Assert.False(font.Items.ContainsKey("Encoding"));
            PdfDictionary descriptor = Assert.IsType<PdfDictionary>(PdfObjectLookup.Resolve(output.Objects, font.Items["FontDescriptor"]));
            Assert.Equal(4, (int)((PdfNumber)descriptor.Items["Flags"]).Value & 36);
        }
        Assert.Contains("\u03B1\u03B2\u2211", PdfDocument.Load(new MemoryStream(converted)).ExtractText(), StringComparison.Ordinal);
        // Viewers position non-embedded standard fonts by the Adobe metrics, so the embedded fonts keep those advances.
        var fonts = (PdfDictionary)PdfObjectLookup.Resolve(output.Objects, output.Pages[0].GetFontInspectionResources()!.Items["Font"])!;
        var symbol = (PdfDictionary)PdfObjectLookup.Resolve(output.Objects, fonts.Items["F1"])!;
        double[] widths = ((PdfArray)PdfObjectLookup.Resolve(output.Objects, symbol.Items["Widths"])!).Items.Select(item => ((PdfNumber)item).Value).ToArray();
        int firstChar = (int)((PdfNumber)symbol.Items["FirstChar"]).Value;
        Assert.Equal(713D, widths[65 - firstChar]);
        Assert.Equal(631D, widths[97 - firstChar]);
        Assert.Equal(549D, widths[98 - firstChar]);

        AssertVeraPdfPasses(converted, flavour);
    }

    [Fact]
    public void ConvertToPdfA_RefusesASymbolSubstituteWhoseWidthsDifferFromThePage() {
        byte[] source = RawPdf.Build("BT /F1 24 Tf 20 120 Td (a) Tj ET\n", resources: "/Font << /F1 5 0 R >>",
            extraObjects: new[] { "<< /Type /Font /Subtype /Type1 /BaseFont /Symbol /FirstChar 97 /LastChar 97 /Widths [100] >>" });

        PdfAAttempt result = PdfDocument.Load(new MemoryStream(source)).TryConvertToPdfA();

        Assert.False(result.Succeeded);
        Assert.Equal(PdfEmbeddedFontFamily.TryFromSystem("Symbol", out _) ? PdfAConversionRefusalReason.FontMetricsMismatch : PdfAConversionRefusalReason.FontNotEmbeddable,
            Assert.Single(result.Report.Violations).Reason);
    }

    [Theory]
    // A bare CFF program filed as Type 1, an OpenType one labelled as bare CFF, and a symbolic TrueType font with an Encoding.
    [InlineData("cff")]
    [InlineData("opentype")]
    [InlineData("symbolic")]
    public void ConvertToPdfA_FilesFontProgramsAndButtonAppearancesTheWayPdfARequires(string kind) {
        byte[] program = kind == "symbolic" ? TrueTypeWithoutUnicodeCmap() : File.ReadAllBytes(PdfComplianceTestFonts.FindBundledOpenTypeCffFont()!);
        double width = 578.613D;
        int letter = 'A';
        if (kind != "symbolic") {
            byte[] cff = PdfCffFontProgram.TryExtractOpenTypeCff(program)!;
            PdfCffFontProgram face = PdfCffFontProgram.TryParse(cff)!;
            // Not every glyph states its width before calling a subroutine.
            letter = Enumerable.Range('A', 26).First(code => face.TryGetGlyph(((char)code).ToString(), out int glyph) && face.GetAdvance(glyph) is not null);
            Assert.True(face.TryGetGlyph(((char)letter).ToString(), out int drawn));
            width = face.GetAdvance(drawn)!.Value * face.FontMatrix[0] * 1000D;
            if (kind == "cff") program = cff;
        }
        byte[] Build(string fontFile, string streamEntries) => RawPdf.Build("BT /F1 24 Tf 20 100 Td (" + (char)letter + ") Tj ET\n", resources: "/Font << /F1 5 0 R >>", pageEntries: "/Annots [8 0 R]",
            catalogEntries: "/AcroForm << /Fields [8 0 R] >>",
            extraObjects: new[] {
                "<< /Type /Font /Subtype /" + (kind == "symbolic" ? "TrueType" : "Type1") + " /BaseFont /Embedded /FirstChar " + letter + " /LastChar " + letter + " /Widths [" +
                    width.ToString("0.###", CultureInfo.InvariantCulture) + "] /Encoding /WinAnsiEncoding /FontDescriptor 6 0 R >>",
                "<< /Type /FontDescriptor /FontName /Embedded /Flags " + (kind == "symbolic" ? "4" : "32") +
                    " /FontBBox [-500 -300 1300 1000] /ItalicAngle 0 /Ascent 950 /Descent -250 /CapHeight 640 /StemV 80 /" +
                    fontFile + " 7 0 R >>",
                RawPdf.Stream(streamEntries, RawPdf.Latin1(program)),
                "<< /Type /Annot /Subtype /Widget /FT /Btn /Ff 65536 /T (Print) /Rect [100 20 140 40] /F 4 /AP << /N 9 0 R >> >>",
                RawPdf.Stream("/Type /XObject /Subtype /Form /BBox [0 0 40 20]", "0 0 1 rg 0 0 40 20 re f")
            });
        byte[] source = kind switch {
            "cff" => Build("FontFile", string.Empty),
            "opentype" => Build("FontFile3", "/Subtype /Type1C"),
            _ => Build("FontFile2", string.Empty)
        };

        PdfAAttempt result = PdfDocument.Load(new MemoryStream(source)).TryConvertToPdfA();

        Assert.True(result.Succeeded, string.Join(Environment.NewLine, result.Report.Violations));
        Assert.Contains(result.Report.Changes, change => change.Kind == PdfAConversionChangeKind.AnnotationAppearanceUpdated && change.ObjectNumber == 8);
        Assert.Equal(((char)letter).ToString(), PdfReadDocument.Open(result.ToBytes()).ExtractText().Trim());
        // The conversion and the renderer must both use the program's own glyphs, which a correctly filed program draws.
        byte[] filed = kind switch {
            "cff" => Build("FontFile3", "/Subtype /Type1C"),
            "opentype" => Build("FontFile3", "/Subtype /OpenType"),
            _ => source
        };
        AssertRendersSame(filed, result.ToBytes());
        AssertRendersSame(filed, source);
        AssertVeraPdfPasses(result.ToBytes(), "2b");
    }

    [Fact]
    public void ConvertToPdfA_KeepsTheStateOfEachButtonThatSharesAnAppearance() {
        const string box = "<< /Type /Annot /Subtype /Widget /FT /Btn /F 4 /AP 7 0 R ";
        byte[] source = RawPdf.Build("0 g 0 0 10 10 re f\n", pageEntries: "/Annots [5 0 R 6 0 R]",
            catalogEntries: "/AcroForm << /Fields [5 0 R 6 0 R] >>",
            extraObjects: new[] {
                box + "/T (First) /Rect [10 100 50 120] /AS /On >>",
                box + "/T (Second) /Rect [100 100 140 120] /AS /Off >>",
                "<< /N 8 0 R >>",
                RawPdf.Stream("/Type /XObject /Subtype /Form /BBox [0 0 40 20]", "0 0 1 rg 0 0 40 20 re f")
            });

        PdfAAttempt result = PdfDocument.Load(new MemoryStream(source)).TryConvertToPdfA();

        Assert.True(result.Succeeded, string.Join(Environment.NewLine, result.Report.Violations));
        AssertRendersSame(source, result.ToBytes());
        AssertVeraPdfPasses(result.ToBytes(), "2b");
    }

    // The second font needs its program filed differently, which must not undo what the first one relies on.
    [Theory]
    [InlineData("truetype")]
    [InlineData("cff")]
    public void ConvertToPdfA_FilesAProgramThatTwoFontsShareForBothOfThem(string kind) {
        byte[] program = File.ReadAllBytes(kind == "cff" ? PdfComplianceTestFonts.FindBundledOpenTypeCffFont()! : PdfComplianceTestFonts.FindBundledTrueTypeFont()!);
        double width = 578.613D;
        int letter = 'A', glyph = 0;
        if (kind == "cff") {
            program = PdfCffFontProgram.TryExtractOpenTypeCff(program)!;
            PdfCffFontProgram face = PdfCffFontProgram.TryParse(program)!;
            letter = Enumerable.Range('A', 26).First(code => face.TryGetGlyph(((char)code).ToString(), out glyph) && face.GetAdvance(glyph) is not null);
            width = face.GetAdvance(glyph)!.Value * face.FontMatrix[0] * 1000D;
        }
        string advance = width.ToString("0.###", CultureInfo.InvariantCulture);
        string Simple(string subtype, int descriptor) => "<< /Type /Font /Subtype /" + subtype + " /BaseFont /Shared /FirstChar " + letter + " /LastChar " + letter +
            " /Widths [" + advance + "] /Encoding /WinAnsiEncoding /FontDescriptor " + descriptor + " 0 R >>";
        string Descriptor(string fontFile) => "<< /Type /FontDescriptor /FontName /Shared /Flags 32 /FontBBox [-500 -300 1300 1000] /ItalicAngle 0 " +
            "/Ascent 950 /Descent -250 /CapHeight 640 /StemV 80 /" + fontFile + " 9 0 R >>";
        string second = kind == "cff" ? "<" + glyph.ToString("X4", CultureInfo.InvariantCulture) + ">" : "(A)";
        byte[] source = RawPdf.Build("BT /F1 24 Tf 20 100 Td (" + (char)letter + ") Tj /F2 24 Tf 40 0 Td " + second + " Tj ET\n",
            resources: "/Font << /F1 5 0 R /F2 6 0 R >>", extraObjects: new[] {
                Simple(kind == "cff" ? "Type1" : "TrueType", 7),
                kind == "cff"
                    ? "<< /Type /Font /Subtype /Type0 /BaseFont /Shared /Encoding /Identity-H /DescendantFonts [<< /Type /Font /Subtype /CIDFontType0 /BaseFont /Shared " +
                        "/CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >> /DW " + advance + " /FontDescriptor 8 0 R >>] >>"
                    : Simple("TrueType", 8),
                Descriptor("FontFile3"),
                Descriptor(kind == "cff" ? "FontFile3" : "FontFile"),
                RawPdf.Stream("/Subtype /" + (kind == "cff" ? "Type1C" : "OpenType"), RawPdf.Latin1(program))
            });

        PdfAAttempt result = PdfDocument.Load(new MemoryStream(source)).TryConvertToPdfA();

        Assert.True(result.Succeeded, string.Join(Environment.NewLine, result.Report.Violations));
        PdfAAttempt again = PdfDocument.Load(new MemoryStream(result.ToBytes())).TryConvertToPdfA();
        Assert.True(again.Succeeded, string.Join(Environment.NewLine, again.Report.Violations));
        Assert.DoesNotContain(again.Report.Changes,
            static change => change.Kind == PdfAConversionChangeKind.FontDescriptorUpdated);
        AssertVeraPdfPasses(result.ToBytes(), "2b");
    }

    [Fact]
    public void ConvertToPdfA_DropsWidthsPastTheLastOneByteCode() {
        byte[] source = RawPdf.Build("BT /F1 12 Tf 10 10 Td (A) Tj ET\n", resources: "/Font << /F1 5 0 R >>",
            extraObjects: new[] {
                "<< /Type /Font /Subtype /Type3 /FontBBox [0 0 1000 1000] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /g1 6 0 R >> " +
                    "/Encoding << /Type /Encoding /Differences [65 /g1] >> /FirstChar 65 /LastChar 65 /Widths [" +
                    string.Join(" ", Enumerable.Repeat("1000", 192)) + "] /Resources << >> >>",
                RawPdf.Stream(string.Empty, "1000 0 0 0 1000 1000 d1 0 0 1000 1000 re f")
            });

        string converted = RawPdf.Latin1(PdfDocument.Load(new MemoryStream(source)).TryConvertToPdfA().ToBytes());

        Assert.Contains("/LastChar 255", converted, StringComparison.Ordinal);
        Assert.DoesNotContain("/LastChar 256", converted, StringComparison.Ordinal);
    }

    [Fact]
    public void ConvertToPdfA_KeepsDifferencesThatAnotherFontWithTheSameEncodingDraws() {
        byte[] program = File.ReadAllBytes(PdfComplianceTestFonts.FindBundledTrueTypeFont()!);
        const string font = "<< /Type /Font /Subtype /TrueType /BaseFont /Carlito /FirstChar 65 /LastChar 66 /Widths [578.613 543.945] /Encoding 8 0 R /FontDescriptor 6 0 R >>";
        // Only the second font draws code 66, whose name PDF/A does not allow.
        byte[] source = RawPdf.Build("BT /F1 24 Tf 20 100 Td (A) Tj /F2 24 Tf 40 0 Td (B) Tj ET\n", resources: "/Font << /F1 5 0 R /F2 9 0 R >>",
            extraObjects: new[] {
                font,
                "<< /Type /FontDescriptor /FontName /Carlito /Flags 32 /FontBBox [-500 -300 1300 1000] /ItalicAngle 0 /Ascent 950 /Descent -250 /CapHeight 640 /StemV 80 /FontFile2 7 0 R >>",
                RawPdf.Stream("/Length1 " + program.Length.ToString(CultureInfo.InvariantCulture), RawPdf.Latin1(program)),
                "<< /Type /Encoding /BaseEncoding /WinAnsiEncoding /Differences [66 /unlistedname] >>",
                font
            });

        PdfAAttempt result = PdfDocument.Load(new MemoryStream(source)).TryConvertToPdfA();

        Assert.Contains(result.Report.Violations, static violation => violation.Reason == PdfAConversionRefusalReason.FontEncodingNotCompliant);
    }

    [Theory]
    [InlineData(" /ToUnicode 10 0 R")]
    [InlineData("")]
    public void ConvertToPdfA_ChecksOnlyTheWidthsOfVisibleTextInAFontWithItsOwnCMap(string toUnicode) {
        byte[] program = File.ReadAllBytes(PdfComplianceTestFonts.FindBundledTrueTypeFont()!);
        int metrics = FindTable(program, "hmtx", out _);
        double width = ((program[metrics + 40] << 8) | program[metrics + 41]) * 1000D / 2048D;
        const string systemInfo = "/CIDSystemInfo << /Registry (Test) /Ordering (Own) /Supplement 0 >>";
        // Code 1 draws glyph 10 with its own width; code 2 draws glyph 11, whose width in the font dictionary is wrong.
        byte[] Build(string invisible) => RawPdf.Build("BT /F1 24 Tf 20 100 Td <01> Tj " + invisible + " <02> Tj ET\n", resources: "/Font << /F1 5 0 R >>",
            extraObjects: new[] {
                "<< /Type /Font /Subtype /Type0 /BaseFont /Carlito /Encoding 6 0 R /DescendantFonts [7 0 R]" + toUnicode + " >>",
                RawPdf.Stream("/Type /CMap /CMapName /Own " + systemInfo, "/CIDInit /ProcSet findresource begin 12 dict begin begincmap\n" +
                    systemInfo + " def\n/CMapName /Own def /CMapType 1 def /WMode 0 def\n1 begincodespacerange\n<00> <FF>\nendcodespacerange\n" +
                    "1 begincidrange\n<01> <02> 10\nendcidrange\nendcmap CMapName currentdict /CMap defineresource pop end end"),
                "<< /Type /Font /Subtype /CIDFontType2 /BaseFont /Carlito " + systemInfo + " /CIDToGIDMap /Identity /DW 5000 /W [10 [" +
                    width.ToString("0.###", CultureInfo.InvariantCulture) + "]] /FontDescriptor 8 0 R >>",
                "<< /Type /FontDescriptor /FontName /Carlito /Flags 4 /FontBBox [0 -250 1000 950] /ItalicAngle 0 /Ascent 950 /Descent -250 /CapHeight 640 /StemV 80 /FontFile2 9 0 R >>",
                RawPdf.Stream("/Length1 " + program.Length.ToString(CultureInfo.InvariantCulture), RawPdf.Latin1(program)),
                RawPdf.Stream(string.Empty, "1 begincodespacerange\n<00> <FF>\nendcodespacerange\n1 beginbfrange\n<01> <02> <0041>\nendbfrange")
            });

        PdfAAttempt result = PdfDocument.Load(new MemoryStream(Build("3 Tr"))).TryConvertToPdfA();

        Assert.True(result.Succeeded, string.Join(Environment.NewLine, result.Report.Violations));
        AssertVeraPdfPasses(result.ToBytes(), "2b");
        Assert.Contains(PdfDocument.Load(new MemoryStream(Build("0 Tr"))).TryConvertToPdfA().Report.Violations,
            violation => violation.Reason == PdfAConversionRefusalReason.FontMetricsMismatch);
    }

    // Files that viewers draw without trouble but that PDF/A does not allow as they are.
    [Theory]
    [InlineData("form without resources")]
    [InlineData("DeviceN without colorants")]
    [InlineData("JPEG 2000 with two channels")]
    [InlineData("crop box beyond the limits")]
    public void ConvertToPdfA_RepairsWhatViewersTolerateWithoutChangingThePage(string name) {
        byte[] source = name switch {
            "form without resources" => RawPdf.Build("/X Do\n", resources: "/ExtGState << /G << /ca 0.5 >> >> /XObject << /X 5 0 R >>",
                extraObjects: new[] { RawPdf.Stream("/Type /XObject /Subtype /Form /BBox [0 0 100 100]", "/G gs 1 0 0 rg 10 10 50 50 re f") }),
            "DeviceN without colorants" => RawPdf.Build("/C cs 0.5 0.7 scn 10 10 90 90 re f\n",
                resources: "/ColorSpace << /C [/DeviceN [/SpotA /SpotB] /DeviceRGB 5 0 R] >>",
                extraObjects: new[] { RawPdf.Stream("/FunctionType 4 /Domain [0 1 0 1] /Range [0 1 0 1 0 1]", "{ 1 exch sub exch 1 exch sub 1 }") }),
            "JPEG 2000 with two channels" => RawPdf.Build("q 90 0 0 90 10 10 cm /I Do Q\n", resources: "/XObject << /I 5 0 R >>",
                extraObjects: new[] { Jpeg2000GrayAlpha("/ColorSpace /DeviceGray") }),
            _ => RawPdf.Build("1 0 0 rg 10 10 50 50 re f\n", pageEntries: "/CropBox [-20000 -20000 20000 20000]")
        };

        PdfAAttempt result = PdfDocument.Load(new MemoryStream(source)).TryConvertToPdfA();

        Assert.True(result.Succeeded, string.Join(Environment.NewLine, result.Report.Violations));
        AssertRendersSame(source, result.ToBytes());
        AssertVeraPdfPasses(result.ToBytes(), "2b");
    }

    private static string Jpeg2000GrayAlpha(string entries) {
        byte[] image = File.ReadAllBytes(Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Images", "Jpeg2000",
            "kakadu-lossless-gray-alpha-u8-prog1-layers1-res6.jp2"));
        return RawPdf.Stream("/Type /XObject /Subtype /Image /Filter /JPXDecode /Width 119 /Height 101 " + entries, RawPdf.Latin1(image));
    }

    [Theory]
    [MemberData(nameof(RefusalCases))]
    public void ConvertToPdfA_RefusesWithEveryReasonAndWritesNothing(string name, PdfAConversionRefusalReason reason, PdfComplianceProfile profile) {
        PdfAExportOptions options = new() {
            Profile = profile,
            Attachments = name == "embedded file" ? PdfAAttachmentPolicy.Refuse : PdfAAttachmentPolicy.Remove
        };
        byte[] source = CreateRefusalSource(name);
        PdfDocument document = PdfDocument.Load(new MemoryStream(source));

        PdfAAttempt result = document.TryConvertToPdfA(options);

        Assert.False(result.Succeeded);
        Assert.Null(result.Value);
        Assert.Empty(result.Report.Changes);
        Assert.Contains(result.Report.Violations, violation => violation.Reason == reason);
        Assert.Contains(result.Report.Diagnostics, diagnostic => diagnostic.Code == "PdfA." + reason);
        Assert.Throws<PdfAConversionException>(() => result.ToBytes());
        string path = Path.Combine(Path.GetTempPath(), "officeimo-pdfa-refused-" + Guid.NewGuid().ToString("N") + ".pdf");
        PdfAConversionException exception = Assert.Throws<PdfAConversionException>(() => document.SaveAsPdfA(path, options));
        Assert.False(File.Exists(path));
        Assert.Contains(exception.Report.Violations, violation => violation.Reason == reason);
        using var stream = new MemoryStream();
        Assert.Throws<PdfAConversionException>(() => document.SaveAsPdfA(stream, options));
        Assert.Equal(0, stream.Length);
        PdfAConversionReport? delivered = null;
        options.OnReport = report => delivered = (PdfAConversionReport)report;
        Assert.Throws<PdfAConversionException>(() => document.ToPdfA(options));
        Assert.Contains(delivered!.Violations, violation => violation.Reason == reason);
    }

    [Fact]
    public async Task ToPdfA_ReturnsTheConvertedDocumentAndReportsTheChanges() {
        byte[] source = RawPdf.Build("0 g 20 20 50 50 re f\n");
        using PdfDocument document = PdfDocument.Load(new MemoryStream(source));
        OfficeConversionReport? delivered = null;

        using PdfDocument converted = document.ToPdfA(new PdfAExportOptions { Profile = PdfComplianceProfile.PdfA3B, OnReport = report => delivered = report });
        OfficeConversionResult<PdfDocument> async = await document.ToPdfAAsync(new PdfAExportOptions { Profile = PdfComplianceProfile.PdfA3B });
        using var stream = new MemoryStream();
        OfficeConversionReport saved = await document.SaveAsPdfAAsync(stream, new PdfAExportOptions { Profile = PdfComplianceProfile.PdfA3B });

        PdfAConversionReport report = Assert.IsType<PdfAConversionReport>(delivered);
        Assert.Contains(report.Changes, change => change.Kind == PdfAConversionChangeKind.OutputIntentAdded);
        Assert.Equal(converted.Pages.Count, async.Value.Pages.Count);
        Assert.Contains(Assert.IsType<PdfAConversionReport>(async.Report).Changes, change => change.Kind == PdfAConversionChangeKind.OutputIntentAdded);
        Assert.False(saved.HasLoss);
        AssertVeraPdfPasses(stream.ToArray(), "3b");
        async.Value.Dispose();
    }

    [Fact]
    public void SaveAsPdfA_WritesTheConvertedFileToAStream() {
        byte[] source = RawPdf.Build("0 g 20 20 50 50 re f\n");
        using var stream = new MemoryStream();

        PdfAConversionReport report = PdfDocument.Load(new MemoryStream(source)).SaveAsPdfA(stream,
            new PdfAExportOptions { Profile = PdfComplianceProfile.PdfA3B });

        Assert.Empty(report.Violations);
        Assert.Equal(PdfComplianceProfile.PdfA3B, report.Profile);
        Assert.Contains(report.Changes, change => change.Kind == PdfAConversionChangeKind.OutputIntentAdded);
        AssertVeraPdfPasses(stream.ToArray(), "3b");
    }

    [Fact]
    public void ConvertToPdfA_EmbedsSuppliedFontsWithTheSameChecksAsInstalledOnes() {
        string? fontPath = PdfComplianceTestFonts.FindBundledTrueTypeFont();
        Assert.NotNull(fontPath);
        byte[] font = File.ReadAllBytes(fontPath!);
        PdfTrueTypeFontProgram program = PdfTrueTypeFontProgram.Parse(font);
        string widths = string.Join(" ", "AB".Select(character => {
            Assert.True(program.TryGetGlyphId(character, out int glyph));
            return program.GetExactGlyphWidth1000(glyph).ToString("0.###", CultureInfo.InvariantCulture);
        }));
        // A family no machine installs, so only the supplied face can stand in for it.
        byte[] source = RawPdf.Build("BT /F1 24 Tf 20 120 Td (AB) Tj ET\n", resources: "/Font << /F1 5 0 R >>",
            extraObjects: new[] { "<< /Type /Font /Subtype /TrueType /BaseFont /OfficeIMOArchiveSans /FirstChar 65 /LastChar 66 /Widths [" + widths + "] /Encoding /WinAnsiEncoding >>" });
        PdfAAttempt Convert(PdfAFontSubstitution substitution) => PdfDocument.Load(new MemoryStream(source))
            .TryConvertToPdfA(new PdfAExportOptions { FontSubstitution = substitution });

        PdfAAttempt supplied = Convert(PdfAFontSubstitution.Supplied(new PdfEmbeddedFontFamily("OfficeIMOArchiveSans", font)));
        PdfAAttempt installedOnly = Convert(PdfAFontSubstitution.InstalledFonts);
        byte[] restricted = (byte[])font.Clone();
        WriteFsType(restricted, 0x0002);
        PdfAAttempt licensed = Convert(PdfAFontSubstitution.Supplied(new PdfEmbeddedFontFamily("OfficeIMOArchiveSans", restricted)).ThenInstalledFonts());

        Assert.True(supplied.Succeeded, string.Join(Environment.NewLine, supplied.Report.Violations));
        Assert.Contains(supplied.Report.Changes, change => change.Kind == PdfAConversionChangeKind.FontEmbedded &&
            change.Message.Contains("supplied OfficeIMOArchiveSans face", StringComparison.Ordinal));
        AssertVeraPdfPasses(supplied.ToBytes(), "2b");
        Assert.Equal(PdfAConversionRefusalReason.FontNotEmbeddable, Assert.Single(installedOnly.Report.Violations).Reason);
        PdfAConversionViolation refusal = Assert.Single(licensed.Report.Violations);
        Assert.Equal(PdfAConversionRefusalReason.FontNotEmbeddable, refusal.Reason);
        Assert.Contains("fsType", refusal.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void ConvertToPdfA_ChecksSharedContentAgainstEachPdfA4PageOutputIntent() {
        // Both pages draw one RGB form; the second page declares a CMYK output intent of its own.
        byte[] cmyk = new byte[128];
        cmyk[3] = 128;
        cmyk[8] = 4;
        Encoding.ASCII.GetBytes("prtrCMYKLab ", 0, 12, cmyk, 12);
        Encoding.ASCII.GetBytes("acsp", 0, 4, cmyk, 36);
        byte[] source = RawPdf.Build("/X1 Do\n", resources: "/XObject << /X1 6 0 R >>", kids: "3 0 R 5 0 R",
            extraObjects: new[] {
                "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Resources << /XObject << /X1 6 0 R >> >> /Contents 7 0 R /OutputIntents [8 0 R] >>",
                RawPdf.Stream("/Type /XObject /Subtype /Form /BBox [0 0 20 20] /Resources << >>", "1 0 0 rg 0 0 10 10 re f\n"),
                RawPdf.Stream(string.Empty, "/X1 Do\n"),
                "<< /Type /OutputIntent /S /GTS_PDFA1 /OutputConditionIdentifier (Press) /DestOutputProfile 9 0 R >>",
                RawPdf.Stream("/N 4", RawPdf.Latin1(cmyk))
            });

        PdfAAttempt result = PdfDocument.Load(new MemoryStream(source)).TryConvertToPdfA(new PdfAExportOptions { Profile = PdfComplianceProfile.PdfA4 });

        PdfAConversionViolation violation = Assert.Single(result.Report.Violations, violation => violation.Reason == PdfAConversionRefusalReason.DeviceColorNotCharacterized);
        Assert.StartsWith("page 2", violation.Location, StringComparison.Ordinal);
    }

    [Fact]
    public void ConvertToPdfA_RecordsColourOfDeepRepeatedFormsOncePerPage() {
        // Each form draws the one below it twice, 60 levels deep: 2^60 paths through a handful of objects.
        const int depth = 60;
        var objects = new List<string> {
            "<< /Type /OutputIntent /S /GTS_PDFA1 /OutputConditionIdentifier (sRGB) /DestOutputProfile 6 0 R >>",
            RawPdf.Stream("/N 3", RawPdf.Latin1(PdfIccProfiles.SrgbIec6196621)),
            RawPdf.Stream("/Type /XObject /Subtype /Form /BBox [0 0 1 1] /Resources << >>", "1 0 0 rg 0 0 1 1 re f\n")
        };
        for (int level = 1; level < depth; level++) {
            int below = 7 + level - 1;
            objects.Add(RawPdf.Stream("/Type /XObject /Subtype /Form /BBox [0 0 1 1] /Resources << /XObject << /F " +
                below.ToString(CultureInfo.InvariantCulture) + " 0 R >> >>", "/F Do /F Do\n"));
        }
        byte[] source = RawPdf.Build("/F Do\n", resources: "/XObject << /F " + (7 + depth - 1).ToString(CultureInfo.InvariantCulture) + " 0 R >>",
            pageEntries: "/OutputIntents [5 0 R]", extraObjects: objects.ToArray());

        PdfAAttempt result = PdfDocument.Load(new MemoryStream(source)).TryConvertToPdfA(new PdfAExportOptions { Profile = PdfComplianceProfile.PdfA4 });

        Assert.True(result.Succeeded, string.Join(Environment.NewLine, result.Report.Violations));
    }

    [Fact]
    public void ConvertToPdfA_RefusesInvisibleSymbolTextThatDrawsNotdef() {
        // Code 0x80 has no glyph in the Symbol encoding; rendering mode 3 hides the text but it still references .notdef.
        byte[] source = RawPdf.Build("BT /F1 24 Tf 3 Tr 20 120 Td <80> Tj ET\n", resources: "/Font << /F1 5 0 R >>",
            extraObjects: new[] { "<< /Type /Font /Subtype /Type1 /BaseFont /Symbol >>" });

        PdfAAttempt result = PdfDocument.Load(new MemoryStream(source)).TryConvertToPdfA();

        Assert.Equal(PdfAConversionRefusalReason.FontGlyphMissing, Assert.Single(result.Report.Violations).Reason);
    }

    [Theory]
    [InlineData("Dingbats")]
    [InlineData("ITCZapfDingbats")]
    public void ConvertToPdfA_ReadsDingbatsAliasesInTheZapfDingbatsEncoding(string baseFont) {
        // 0x80 is a ZapfDingbats glyph but has no StandardEncoding name; only the missing substitute should stop conversion.
        byte[] source = RawPdf.Build("BT /F1 24 Tf 20 120 Td <80> Tj ET\n", resources: "/Font << /F1 5 0 R >>",
            extraObjects: new[] { "<< /Type /Font /Subtype /Type1 /BaseFont /" + baseFont + " >>" });

        PdfAAttempt result = PdfDocument.Load(new MemoryStream(source))
            .TryConvertToPdfA(new PdfAExportOptions { FontSubstitution = PdfAFontSubstitution.None });

        Assert.Equal(PdfAConversionRefusalReason.FontNotEmbeddable, Assert.Single(result.Report.Violations).Reason);
    }

    [Fact]
    public void TryAddWindowsUnicodeRecord_PointsEveryRecordOfAFormat12OnlyCmapAtItsSubtable() {
        string? path = PdfComplianceTestFonts.FindBundledTrueTypeFont();
        Assert.NotNull(path);
        byte[] carlito = File.ReadAllBytes(path!);
        Assert.True(PdfTrueTypeFontProgram.Parse(carlito).TryGetGlyphId('A', out int glyphA));
        // One (0,4) record for a format-12 subtable mapping 'A' and 'B'.
        var cmap = new List<byte>();
        void U16(int value) { cmap.Add((byte)(value >> 8)); cmap.Add((byte)value); }
        void U32(uint value) { U16((int)(value >> 16)); U16((int)(value & 0xFFFF)); }
        U16(0); U16(1); U16(0); U16(4); U32(12);
        U16(12); U16(0); U32(28); U32(0); U32(1); U32('A'); U32('B'); U32((uint)glyphA);
        byte[] font = ReplaceTable(carlito, "cmap", cmap.ToArray());

        byte[] patched = PdfTrueTypeUnicodeCmap.TryAddWindowsUnicodeRecord(font)!;

        Assert.NotNull(patched);
        int table = FindTable(patched, "cmap", out _);
        int count = (patched[table + 2] << 8) | patched[table + 3];
        var encodings = new List<(int, int)>();
        for (int index = 0; index < count; index++) {
            int record = table + 4 + index * 8;
            encodings.Add(((patched[record] << 8) | patched[record + 1], (patched[record + 2] << 8) | patched[record + 3]));
            int subtable = table + ReadUInt32(patched, record + 4);
            Assert.Equal(12, (patched[subtable] << 8) | patched[subtable + 1]);
            Assert.Equal((int)'A', ReadUInt32(patched, subtable + 16));
            Assert.Equal(glyphA, ReadUInt32(patched, subtable + 24));
        }
        Assert.Equal(new[] { (0, 4), (3, 1), (3, 10) }, encodings);
        Assert.True(PdfTrueTypeFontProgram.Parse(patched).TryGetGlyphId('B', out int glyphB));
        Assert.Equal(glyphA + 1, glyphB);
        Assert.Null(PdfTrueTypeUnicodeCmap.TryAddWindowsUnicodeRecord(patched));
    }

    private static int ReadUInt32(byte[] data, int offset) =>
        (data[offset] << 24) | (data[offset + 1] << 16) | (data[offset + 2] << 8) | data[offset + 3];

    private static int FindTable(byte[] font, string tag, out int length) {
        int count = (font[4] << 8) | font[5];
        for (int index = 0; index < count; index++) {
            int record = 12 + index * 16;
            if (Encoding.ASCII.GetString(font, record, 4) != tag) continue;
            length = ReadUInt32(font, record + 12);
            return ReadUInt32(font, record + 8);
        }
        throw new InvalidOperationException("Missing " + tag + " table.");
    }

    /// <summary>Rebuilds an sfnt with one table replaced; table checksums are not recomputed because no reader here checks them.</summary>
    private static byte[] ReplaceTable(byte[] font, string tag, byte[] replacement) {
        int count = (font[4] << 8) | font[5];
        var bodies = new List<(byte[] Record, byte[] Body)>();
        for (int index = 0; index < count; index++) {
            int record = 12 + index * 16;
            byte[] entry = font.Skip(record).Take(16).ToArray();
            byte[] body = Encoding.ASCII.GetString(font, record, 4) == tag
                ? replacement
                : font.Skip(ReadUInt32(font, record + 8)).Take(ReadUInt32(font, record + 12)).ToArray();
            bodies.Add((entry, body));
        }
        var output = new List<byte>(font.Take(12 + count * 16));
        for (int index = 0; index < count; index++) {
            while (output.Count % 4 != 0) output.Add(0);
            int offset = output.Count, length = bodies[index].Body.Length, record = 12 + index * 16;
            output[record + 8] = (byte)(offset >> 24); output[record + 9] = (byte)(offset >> 16); output[record + 10] = (byte)(offset >> 8); output[record + 11] = (byte)offset;
            output[record + 12] = (byte)(length >> 24); output[record + 13] = (byte)(length >> 16); output[record + 14] = (byte)(length >> 8); output[record + 15] = (byte)length;
            output.AddRange(bodies[index].Body);
        }
        while (output.Count % 4 != 0) output.Add(0);
        return output.ToArray();
    }

    private static void WriteFsType(byte[] font, ushort fsType) {
        int count = (font[4] << 8) | font[5];
        for (int index = 0; index < count; index++) {
            int record = 12 + index * 16;
            if (Encoding.ASCII.GetString(font, record, 4) != "OS/2") continue;
            int offset = (font[record + 8] << 24) | (font[record + 9] << 16) | (font[record + 10] << 8) | font[record + 11];
            font[offset + 8] = (byte)(fsType >> 8);
            font[offset + 9] = (byte)fsType;
            return;
        }
        throw new InvalidOperationException("The test font has no OS/2 table.");
    }

    public static TheoryData<string, PdfAConversionRefusalReason, PdfComplianceProfile> RefusalCases() => new() {
        { "signature", PdfAConversionRefusalReason.SignedDocument, PdfComplianceProfile.PdfA2B },
        { "composite font", PdfAConversionRefusalReason.FontNotEmbeddable, PdfComplianceProfile.PdfA2B },
        { "unnamed glyph", PdfAConversionRefusalReason.FontGlyphMissing, PdfComplianceProfile.PdfA2B },
        { "invisible notdef", PdfAConversionRefusalReason.FontGlyphMissing, PdfComplianceProfile.PdfA2B },
        { "truetype differences", PdfAConversionRefusalReason.FontEncodingNotCompliant, PdfComplianceProfile.PdfA2B },
        { "font collection", PdfAConversionRefusalReason.FontNotEmbeddable, PdfComplianceProfile.PdfA2B },
        { "type 1 program starting with white space", PdfAConversionRefusalReason.FontNotEmbeddable, PdfComplianceProfile.PdfA2B },
        { "type 1 program starting with digits", PdfAConversionRefusalReason.FontNotEmbeddable, PdfComplianceProfile.PdfA2B },
        { "empty font program", PdfAConversionRefusalReason.FontNotEmbeddable, PdfComplianceProfile.PdfA2B },
        { "symbolic notdef", PdfAConversionRefusalReason.FontGlyphMissing, PdfComplianceProfile.PdfA2B },
        { "graphics state font", PdfAConversionRefusalReason.FontNotEmbeddable, PdfComplianceProfile.PdfA2B },
        { "type3 glyph", PdfAConversionRefusalReason.FontGlyphMissing, PdfComplianceProfile.PdfA2B },
        { "button without states", PdfAConversionRefusalReason.AnnotationAppearanceMissing, PdfComplianceProfile.PdfA2B },
        { "widths", HasHelveticaSubstitute() ? PdfAConversionRefusalReason.FontMetricsMismatch : PdfAConversionRefusalReason.FontNotEmbeddable, PdfComplianceProfile.PdfA2B },
        { "type3 unicode", PdfAConversionRefusalReason.UnicodeMappingUnavailable, PdfComplianceProfile.PdfA2U },
        { "cmyk", PdfAConversionRefusalReason.DeviceColorNotCharacterized, PdfComplianceProfile.PdfA2B },
        { "icc", PdfAConversionRefusalReason.InvalidIccProfile, PdfComplianceProfile.PdfA2B },
        { "output intents", PdfAConversionRefusalReason.ConflictingOutputIntents, PdfComplianceProfile.PdfA2B },
        { "no appearance", PdfAConversionRefusalReason.AnnotationAppearanceMissing, PdfComplianceProfile.PdfA2B },
        { "screen", PdfAConversionRefusalReason.ForbiddenAnnotation, PdfComplianceProfile.PdfA2B },
        { "embedded file", PdfAConversionRefusalReason.EmbeddedFileNotAllowed, PdfComplianceProfile.PdfA2B },
        { "postscript", PdfAConversionRefusalReason.ForbiddenXObject, PdfComplianceProfile.PdfA2B },
        { "blend mode", PdfAConversionRefusalReason.ForbiddenGraphicsState, PdfComplianceProfile.PdfA2B },
        { "nesting", PdfAConversionRefusalReason.ImplementationLimitExceeded, PdfComplianceProfile.PdfA2B },
        { "external stream", PdfAConversionRefusalReason.UnsupportedStream, PdfComplianceProfile.PdfA2B },
        { "inline image", PdfAConversionRefusalReason.InlineImageNotCompliant, PdfComplianceProfile.PdfA2B },
        { "operator", PdfAConversionRefusalReason.ContentNotCompliant, PdfComplianceProfile.PdfA2B },
        { "xfa", PdfAConversionRefusalReason.DynamicXfaForm, PdfComplianceProfile.PdfA2B },
        { "no attachment", PdfAConversionRefusalReason.EmbeddedFileRequired, PdfComplianceProfile.PdfA4F },
        { "resource only the page defines", PdfAConversionRefusalReason.ContentNotCompliant, PdfComplianceProfile.PdfA2B },
        { "marked content defined twice", PdfAConversionRefusalReason.ContentNotCompliant, PdfComplianceProfile.PdfA2B },
        { "type3 width beyond the range", PdfAConversionRefusalReason.FontMetricsMismatch, PdfComplianceProfile.PdfA2B },
        { "conflicting spot colours", PdfAConversionRefusalReason.ContentNotCompliant, PdfComplianceProfile.PdfA2B },
        { "spot colours that differ in a narrow range", PdfAConversionRefusalReason.ContentNotCompliant, PdfComplianceProfile.PdfA2B },
        { "two channel soft mask", PdfAConversionRefusalReason.UnsupportedStream, PdfComplianceProfile.PdfA2B },
        { "undefined resource", PdfAConversionRefusalReason.ContentNotCompliant, PdfComplianceProfile.PdfA4 },
        { "page output intents", PdfAConversionRefusalReason.ConflictingOutputIntents, PdfComplianceProfile.PdfA4 }
    };

    [Fact]
    public void ConvertToPdfA_ListsEveryViolationByObject() {
        byte[] source = RawPdf.Build(
            "0 0 0 1 k 0 0 10 10 re f\n/G1 gs\n",
            resources: "/ExtGState << /G1 5 0 R >>",
            pageEntries: "/Annots [6 0 R]",
            extraObjects: new[] {
                "<< /Type /ExtGState /BM /Weird >>",
                "<< /Type /Annot /Subtype /Watermark /Rect [10 10 50 50] /F 4 >>"
            });

        PdfAAttempt result = PdfDocument.Load(new MemoryStream(source)).TryConvertToPdfA();

        Assert.Contains(result.Report.Violations, violation => violation.Reason == PdfAConversionRefusalReason.DeviceColorNotCharacterized && violation.ObjectNumber == 3);
        Assert.Contains(result.Report.Violations, violation => violation.Reason == PdfAConversionRefusalReason.ForbiddenGraphicsState && violation.ObjectNumber == 5);
        Assert.Contains(result.Report.Violations, violation => violation.Reason == PdfAConversionRefusalReason.AnnotationAppearanceMissing && violation.ObjectNumber == 6);
    }

    private static byte[] CreateRefusalSource(string name) => name switch {
        "signature" => RawPdf.Build("0 g 0 0 10 10 re f\n",
            catalogEntries: "/AcroForm << /Fields [5 0 R] /SigFlags 3 >>",
            extraObjects: new[] {
                "<< /FT /Sig /T (Approval) /V 6 0 R >>",
                "<< /Type /Sig /Filter /Adobe.PPKLite /SubFilter /adbe.pkcs7.detached /ByteRange [0 10 20 10] /Contents <00000000> >>"
            }),
        "composite font" => RawPdf.Build("BT /F1 12 Tf 10 10 Td <0041> Tj ET\n", resources: "/Font << /F1 5 0 R >>",
            extraObjects: new[] {
                "<< /Type /Font /Subtype /Type0 /BaseFont /MSMincho /Encoding /Identity-H /DescendantFonts [6 0 R] >>",
                "<< /Type /Font /Subtype /CIDFontType2 /BaseFont /MSMincho /CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >> /FontDescriptor 7 0 R >>",
                "<< /Type /FontDescriptor /FontName /MSMincho /Flags 4 /FontBBox [0 0 1000 1000] /ItalicAngle 0 /Ascent 880 /Descent -120 /CapHeight 700 /StemV 80 >>"
            }),
        "unnamed glyph" => RawPdf.Build("BT /F1 12 Tf 10 10 Td (A) Tj ET\n", resources: "/Font << /F1 5 0 R >>",
            extraObjects: new[] { "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding << /Differences [65 /g123] >> >>" }),
        "invisible notdef" => RawPdf.Build("BT 3 Tr /F1 12 Tf 10 10 Td (\\004) Tj ET\n", resources: "/Font << /F1 5 0 R >>",
            extraObjects: new[] { "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>" }),
        "truetype differences" => RawPdf.Build("BT /F1 12 Tf 10 10 Td (A) Tj ET\n", resources: "/Font << /F1 5 0 R >>",
            extraObjects: new[] {
                "<< /Type /Font /Subtype /TrueType /BaseFont /Carlito /FirstChar 65 /LastChar 65 /Widths [606] " +
                    "/Encoding << /BaseEncoding /WinAnsiEncoding /Differences [65 /B] >> /FontDescriptor 6 0 R >>",
                "<< /Type /FontDescriptor /FontName /Carlito /Flags 32 /FontBBox [0 -250 1000 950] /ItalicAngle 0 /Ascent 950 /Descent -250 /CapHeight 640 /StemV 80 /FontFile2 7 0 R >>",
                RawPdf.Stream("/Length1 " + TrueTypeWithoutUnicodeCmap().Length.ToString(CultureInfo.InvariantCulture), RawPdf.Latin1(TrueTypeWithoutUnicodeCmap()))
            }),
        "font collection" => EmbeddedTrueType("ttcf\0\u0002\0\0\0\0\0\u0001", "A"),
        // Only the PFB segment headers, which PDF does not allow, tell where these encrypted sections start.
        "type 1 program starting with white space" => PfbFont(" \u0080\u0081\u0082\u0083\u0084"),
        "type 1 program starting with digits" => PfbFont("12AB\u0080\u0081"),
        "empty font program" => EmbeddedTrueType(string.Empty, "A"),
        "symbolic notdef" => EmbeddedTrueType(RawPdf.Latin1(TrueTypeWithoutUnicodeCmap()), "\\001"),
        "graphics state font" => RawPdf.Build("/G1 gs BT 10 10 Td (A) Tj ET\n", resources: "/ExtGState << /G1 << /Font [5 0 R 12] >> >>",
            extraObjects: new[] { "<< /Type /Font /Subtype /TrueType /BaseFont /NoSuchFace /Encoding /WinAnsiEncoding /FirstChar 65 /LastChar 65 /Widths [600] >>" }),
        "type3 glyph" => RawPdf.Build("BT /F1 12 Tf 10 10 Td (A ) Tj ET\n", resources: "/Font << /F1 5 0 R >>",
            extraObjects: new[] {
                "<< /Type /Font /Subtype /Type3 /FontBBox [0 0 1000 1000] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /g1 6 0 R >> " +
                    "/Encoding << /Type /Encoding /Differences [65 /g1] >> /FirstChar 65 /LastChar 65 /Widths [1000] /Resources << >> >>",
                RawPdf.Stream(string.Empty, "1000 0 0 0 1000 1000 d1 0 0 1000 1000 re f")
            }),
        "button without states" => RawPdf.Build("0 g 0 0 10 10 re f\n", pageEntries: "/Annots [5 0 R]",
            catalogEntries: "/AcroForm << /Fields [5 0 R] >>",
            extraObjects: new[] { "<< /Type /Annot /Subtype /Widget /FT /Btn /T (Box) /Rect [10 10 30 30] /F 4 /AP << /N << /Yes null /Off null >> >> >>" }),
        "widths" => RawPdf.Build("BT /F1 12 Tf 10 10 Td (A) Tj ET\n", resources: "/Font << /F1 5 0 R >>",
            extraObjects: new[] { "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding /FirstChar 65 /LastChar 65 /Widths [100] >>" }),
        "type3 unicode" => RawPdf.Build("BT /F1 12 Tf 10 10 Td (A) Tj ET\n", resources: "/Font << /F1 5 0 R >>",
            extraObjects: new[] {
                "<< /Type /Font /Subtype /Type3 /FontBBox [0 0 1000 1000] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /g1 6 0 R >> " +
                    "/Encoding << /Type /Encoding /Differences [65 /g1] >> /FirstChar 65 /LastChar 65 /Widths [1000] /Resources << >> >>",
                RawPdf.Stream(string.Empty, "1000 0 0 0 1000 1000 d1 0 0 1000 1000 re f")
            }),
        // Viewers disagree on whether the form may use a name that its own resources leave out.
        "resource only the page defines" => RawPdf.Build("/X Do\n", resources: "/ExtGState << /G << /ca 0.5 >> >> /XObject << /X 5 0 R >>",
            extraObjects: new[] { RawPdf.Stream("/Type /XObject /Subtype /Form /BBox [0 0 100 100] /Resources << /ProcSet [/PDF] >>", "/G gs 0 g 0 0 50 50 re f") }),
        "marked content defined twice" => RawPdf.Build("/A Do /B Do\n", resources: "/XObject << /A 5 0 R /B 6 0 R >>",
            extraObjects: new[] {
                RawPdf.Stream("/Type /XObject /Subtype /Form /BBox [0 0 100 100] /Resources << /XObject << /F 7 0 R >> /Properties << /P << /ActualText (first) >> >> >>", "/F Do"),
                RawPdf.Stream("/Type /XObject /Subtype /Form /BBox [0 0 100 100] /Resources << /XObject << /F 7 0 R >> /Properties << /P << /ActualText (second) >> >> >>", "/F Do"),
                RawPdf.Stream("/Type /XObject /Subtype /Form /BBox [0 0 100 100] /Resources << /ProcSet [/PDF] >>", "/Span /P BDC 0 g 0 0 50 50 re f EMC")
            }),
        // Covering code 66 with its width would move the visible text after it.
        "type3 width beyond the range" => RawPdf.Build("BT /F1 12 Tf 10 10 Td 3 Tr (B) Tj 0 Tr (A) Tj ET\n", resources: "/Font << /F1 5 0 R >>",
            extraObjects: new[] {
                "<< /Type /Font /Subtype /Type3 /FontBBox [0 0 1000 1000] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /g1 6 0 R >> " +
                    "/Encoding << /Type /Encoding /Differences [65 /g1 /g1] >> /FirstChar 65 /LastChar 65 /Widths [1000 1000] /Resources << >> >>",
                RawPdf.Stream(string.Empty, "1000 0 0 0 1000 1000 d1 0 0 1000 1000 re f")
            }),
        "conflicting spot colours" => RawPdf.Build("/S cs 0.5 scn 0 0 50 50 re f /T cs 0.5 scn 50 50 99 99 re f\n",
            resources: "/ColorSpace << /S [/Separation /Spot /DeviceRGB 5 0 R] /T [/Separation /Spot /DeviceRGB 6 0 R] >>",
            extraObjects: new[] {
                RawPdf.Stream("/FunctionType 4 /Domain [0 1] /Range [0 1 0 1 0 1]", "{ dup 1 }"),
                RawPdf.Stream("/FunctionType 4 /Domain [0 1] /Range [0 1 0 1 0 1]", "{ 1 exch sub dup 1 }")
            }),
        // The two functions differ only between 0.5001 and 0.5002, where the page paints.
        "spot colours that differ in a narrow range" => RawPdf.Build("/S cs 0.50015 scn 0 0 50 50 re f /T cs 0.50015 scn 50 50 99 99 re f\n",
            resources: "/ColorSpace << /S [/Separation /Spot /DeviceGray 5 0 R] /T [/Separation /Spot /DeviceGray 6 0 R] >>",
            extraObjects: new[] {
                "<< /FunctionType 2 /Domain [0 1] /N 1 /C0 [0] /C1 [0] >>",
                "<< /FunctionType 3 /Domain [0 1] /Bounds [0.5001 0.5002] /Encode [0 1 0 1 0 1] /Functions [5 0 R << /FunctionType 2 /Domain [0 1] /N 1 /C0 [1] /C1 [1] >> 5 0 R] >>"
            }),
        "two channel soft mask" => RawPdf.Build("q 90 0 0 90 10 10 cm /I Do Q\n", resources: "/XObject << /I 5 0 R >>",
            extraObjects: new[] {
                RawPdf.Stream("/Type /XObject /Subtype /Image /Width 1 /Height 1 /BitsPerComponent 8 /ColorSpace /DeviceGray /SMask 6 0 R", "0"),
                Jpeg2000GrayAlpha("/ColorSpace /DeviceGray")
            }),
        "cmyk" => RawPdf.Build("0 0 0 1 k 0 0 10 10 re f\n"),
        "icc" => RawPdf.Build("/CS0 cs 0.5 0.5 0.5 sc 0 0 10 10 re f\n", resources: "/ColorSpace << /CS0 [/ICCBased 5 0 R] >>",
            extraObjects: new[] { RawPdf.Stream("/N 3", "not an ICC profile") }),
        "output intents" => RawPdf.Build("0 g 0 0 10 10 re f\n",
            catalogEntries: "/OutputIntents [5 0 R 6 0 R]",
            extraObjects: new[] {
                "<< /Type /OutputIntent /S /GTS_PDFA1 /OutputConditionIdentifier (sRGB) /DestOutputProfile 7 0 R >>",
                "<< /Type /OutputIntent /S /GTS_PDFX /OutputConditionIdentifier (sRGB) /DestOutputProfile 8 0 R >>",
                RawPdf.Stream("/N 3", RawPdf.Latin1(PdfIccProfiles.SrgbIec6196621)),
                RawPdf.Stream("/N 3", RawPdf.Latin1(PdfIccProfiles.SrgbIec6196621))
            }),
        "no appearance" => RawPdf.Build("0 g 0 0 10 10 re f\n", pageEntries: "/Annots [5 0 R]",
            extraObjects: new[] { "<< /Type /Annot /Subtype /Watermark /Rect [10 10 50 50] /F 4 >>" }),
        "screen" => RawPdf.Build("0 g 0 0 10 10 re f\n", pageEntries: "/Annots [5 0 R]",
            extraObjects: new[] {
                "<< /Type /Annot /Subtype /Screen /Rect [10 10 50 50] /F 4 /AP << /N 6 0 R >> >>",
                RawPdf.Stream("/Type /XObject /Subtype /Form /BBox [0 0 40 40]", "0 g 0 0 40 40 re f")
            }),
        "embedded file" => RawPdf.Build("0 g 0 0 10 10 re f\n",
            catalogEntries: "/Names << /EmbeddedFiles << /Names [(a.txt) 5 0 R] >> >>",
            extraObjects: new[] {
                "<< /Type /Filespec /F (a.txt) /EF << /F 6 0 R >> >>",
                RawPdf.Stream("/Type /EmbeddedFile", "hello")
            }),
        "postscript" => RawPdf.Build("/P1 Do\n", resources: "/XObject << /P1 5 0 R >>",
            extraObjects: new[] { RawPdf.Stream("/Type /XObject /Subtype /PS", "showpage") }),
        "blend mode" => RawPdf.Build("/G1 gs 0 g 0 0 10 10 re f\n", resources: "/ExtGState << /G1 5 0 R >>",
            extraObjects: new[] { "<< /Type /ExtGState /BM /Weird >>" }),
        "nesting" => RawPdf.Build(string.Concat(Enumerable.Repeat("q ", 30)) + "0 g 0 0 10 10 re f " + string.Concat(Enumerable.Repeat("Q ", 30)) + "\n"),
        "external stream" => RawPdf.Build("/X1 Do\n", resources: "/XObject << /X1 5 0 R >>",
            extraObjects: new[] { RawPdf.Stream("/Type /XObject /Subtype /Form /BBox [0 0 1 1] /F (external.dat)", string.Empty) }),
        "inline image" => RawPdf.Build("q 10 0 0 10 0 0 cm BI /W 1 /H 1 /CS /G /BPC 8 /I true ID \u0080 EI Q\n"),
        "operator" => RawPdf.Build("0 0 m xyz\n"),
        "xfa" => RawPdf.Build("0 g 0 0 10 10 re f\n",
            catalogEntries: "/NeedsRendering true /AcroForm << /Fields [] /XFA 5 0 R >>",
            extraObjects: new[] { RawPdf.Stream(string.Empty, "<xdp:xdp xmlns:xdp=\"http://ns.adobe.com/xdp/\"/>") }),
        "no attachment" => RawPdf.Build("0 g 0 0 10 10 re f\n"),
        "undefined resource" => RawPdf.Build("/Missing gs 0 g 0 0 10 10 re f\n"),
        "page output intents" => RawPdf.Build("0 g 0 0 10 10 re f\n",
            pageEntries: "/OutputIntents [5 0 R 6 0 R]",
            extraObjects: new[] {
                "<< /Type /OutputIntent /S /GTS_PDFA1 /OutputConditionIdentifier (sRGB) /DestOutputProfile 7 0 R >>",
                "<< /Type /OutputIntent /S /GTS_PDFX /OutputConditionIdentifier (sRGB) /DestOutputProfile 8 0 R >>",
                RawPdf.Stream("/N 3", RawPdf.Latin1(PdfIccProfiles.SrgbIec6196621)),
                RawPdf.Stream("/N 3", RawPdf.Latin1(PdfIccProfiles.SrgbIec6196621))
            }),
        _ => throw new ArgumentOutOfRangeException(nameof(name))
    };

    /// <summary>A Type 1 font whose program keeps the segment headers of a PFB file.</summary>
    private static byte[] PfbFont(string encrypted) {
        string Segment(int type, string data) => "\u0080" + (char)type + (char)data.Length + "\0\0\0" + data;
        return RawPdf.Build("BT /F1 12 Tf 10 10 Td (A) Tj ET\n", resources: "/Font << /F1 5 0 R >>",
            extraObjects: new[] {
                "<< /Type /Font /Subtype /Type1 /BaseFont /Own /FirstChar 65 /LastChar 65 /Widths [500] /Encoding /WinAnsiEncoding /FontDescriptor 6 0 R >>",
                "<< /Type /FontDescriptor /FontName /Own /Flags 32 /FontBBox [0 -250 1000 950] /ItalicAngle 0 /Ascent 950 /Descent -250 /CapHeight 640 /StemV 80 /FontFile 7 0 R >>",
                RawPdf.Stream(string.Empty, Segment(1, "%!PS-AdobeFont-1.0\ncurrentfile eexec\n") + Segment(2, encrypted) + "\u0080\u0003")
            });
    }

    /// <summary>A symbolic TrueType font with the given program.</summary>
    private static byte[] EmbeddedTrueType(string program, string text) =>
        RawPdf.Build("BT /F1 12 Tf 10 10 Td (" + text + ") Tj ET\n", resources: "/Font << /F1 5 0 R >>",
            extraObjects: new[] {
                "<< /Type /Font /Subtype /TrueType /BaseFont /Carlito /FirstChar 65 /LastChar 65 /Widths [578.613] /FontDescriptor 6 0 R >>",
                "<< /Type /FontDescriptor /FontName /Carlito /Flags 4 /FontBBox [0 -250 1000 950] /ItalicAngle 0 /Ascent 950 /Descent -250 /CapHeight 640 /StemV 80 /FontFile2 7 0 R >>",
                RawPdf.Stream(string.Empty, program)
            });

    /// <summary>The bundled Carlito face with its Windows Unicode and Macintosh Roman cmaps relabelled to encodings viewers do not use.</summary>
    private static byte[] TrueTypeWithUnicodePlatformCmapOnly() {
        string? path = PdfComplianceTestFonts.FindBundledTrueTypeFont();
        Assert.NotNull(path);
        byte[] font = File.ReadAllBytes(path!);
        int tables = (font[4] << 8) | font[5];
        for (int table = 0; table < tables; table++) {
            int record = 12 + table * 16;
            if (Encoding.ASCII.GetString(font, record, 4) != "cmap") continue;
            int offset = (font[record + 8] << 24) | (font[record + 9] << 16) | (font[record + 10] << 8) | font[record + 11];
            int count = (font[offset + 2] << 8) | font[offset + 3];
            for (int entry = 0; entry < count; entry++) {
                int at = offset + 4 + entry * 8;
                if (font[at + 1] == 3 && font[at + 3] == 1) {
                    font[at + 1] = 0;
                    font[at + 3] = 4;
                } else if (font[at + 1] == 1 && font[at + 3] == 0) {
                    font[at + 3] = 1;
                }
            }
        }
        return font;
    }

    /// <summary>The bundled Carlito face with its Windows Unicode cmap relabelled as a symbol cmap.</summary>
    private static byte[] TrueTypeWithoutUnicodeCmap() {
        string? path = PdfComplianceTestFonts.FindBundledTrueTypeFont();
        Assert.NotNull(path);
        byte[] font = File.ReadAllBytes(path!);
        int tables = (font[4] << 8) | font[5];
        for (int table = 0; table < tables; table++) {
            int record = 12 + table * 16;
            if (Encoding.ASCII.GetString(font, record, 4) != "cmap") continue;
            int offset = (font[record + 8] << 24) | (font[record + 9] << 16) | (font[record + 10] << 8) | font[record + 11];
            int count = (font[offset + 2] << 8) | font[offset + 3];
            for (int entry = 0; entry < count; entry++) {
                int at = offset + 4 + entry * 8;
                if (font[at + 1] == 3 && font[at + 3] == 1) font[at + 3] = 0;
            }
        }
        return font;
    }

    private static bool HasSymbolicSubstitutes() =>
        PdfEmbeddedFontFamily.TryFromSystem("Symbol", out _) && PdfEmbeddedFontFamily.TryFromSystem("Zapf Dingbats", out _);

    private static bool HasHelveticaSubstitute() =>
        new[] { "Arial", "Liberation Sans", "Arimo", "Helvetica" }.Any(family => PdfEmbeddedFontFamily.TryFromSystem(family, out _));

    /// <summary>Compares pixels with the snapshot tolerances; a source drawn from a synthesized appearance still compares by pixels.</summary>
    private static void AssertRendersSame(byte[] source, byte[] converted) {
        var options = new PdfVisualComparisonOptions {
            Scale = 2D,
            ChannelTolerance = 48,
            AllowedDifferenceRatio = 0.000001D,
            IgnoreAntialiasing = true
        };
        PdfVisualComparisonReport report = PdfVisualComparer.Compare(source, converted, options: options);
        Assert.Empty(report.StructuralDifferences);
        foreach (PdfVisualPageComparison page in report.Pages) {
            Assert.False(page.HasSizeDifference, "page " + page.PageNumber + " changed size");
            Assert.True(page.DifferenceRatio <= options.AllowedDifferenceRatio,
                "page " + page.PageNumber + " differs in " + page.DifferentPixels.ToString(CultureInfo.InvariantCulture) + " pixels");
        }
    }

    private static void AssertVeraPdfPasses(byte[] pdf, string flavour) {
        PdfExternalValidator validator = PdfExternalValidator.VeraPdf(flavour);
        if (!validator.IsAvailable) {
            PdfExternalValidator.SkipUnlessRequired(validator);
            return;
        }
        PdfExternalProcessResult result = validator.Run(pdf, "converted-pdfa-" + flavour + ".pdf");
        Assert.True(result.ExitCode == 0, result.GetDiagnosticText());
    }

    /// <summary>Builds small single-page PDFs whose objects the tests control exactly.</summary>
    private static class RawPdf {
        private static readonly Encoding Iso88591 = Encoding.GetEncoding(28591);

        internal static byte[] Build(string content, string resources = "", string pageEntries = "", string catalogEntries = "",
            string contentFilter = "", string trailerEntries = "", string kids = "3 0 R", params string[] extraObjects) {
            var objects = new List<string> {
                "<< /Type /Catalog /Pages 2 0 R " + catalogEntries + " >>",
                "<< /Type /Pages /Kids [" + kids + "] /Count " + kids.Split(new[] { " R" }, StringSplitOptions.RemoveEmptyEntries).Count(part => part.Trim().Length > 0).ToString(CultureInfo.InvariantCulture) + " >>",
                "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Resources << " + resources + " >> /Contents 4 0 R " + pageEntries + " >>",
                Stream(contentFilter, content)
            };
            objects.AddRange(extraObjects);
            var pdf = new StringBuilder("%PDF-1.4\n%âãÏÓ\n");
            var offsets = new List<int>();
            for (int index = 0; index < objects.Count; index++) {
                offsets.Add(pdf.Length);
                pdf.Append(index + 1).Append(" 0 obj\n").Append(objects[index]).Append("\nendobj\n");
            }
            int xref = pdf.Length;
            pdf.Append("xref\n0 ").Append(objects.Count + 1).Append("\n0000000000 65535 f \n");
            foreach (int offset in offsets) pdf.Append(offset.ToString("0000000000", CultureInfo.InvariantCulture)).Append(" 00000 n \n");
            pdf.Append("trailer\n<< /Size ").Append(objects.Count + 1).Append(" /Root 1 0 R ").Append(trailerEntries).Append(" >>\nstartxref\n").Append(xref).Append("\n%%EOF\n");
            return Iso88591.GetBytes(pdf.ToString());
        }

        internal static string Stream(string dictionary, string data) =>
            "<< " + dictionary + " /Length " + data.Length.ToString(CultureInfo.InvariantCulture) + " >>\nstream\n" + data + "\nendstream";

        internal static string Latin1(byte[] data) => Iso88591.GetString(data);

        /// <summary>LZW-encodes text with the PDF defaults (early change 1), returning the bytes as Latin-1 text.</summary>
        internal static string Lzw(string text) {
            byte[] input = Iso88591.GetBytes(text);
            var output = new List<byte>();
            int buffer = 0, bits = 0, width = 9;
            void Write(int code) {
                buffer = (buffer << width) | code;
                bits += width;
                while (bits >= 8) {
                    output.Add((byte)(buffer >> (bits - 8)));
                    bits -= 8;
                    buffer &= (1 << bits) - 1;
                }
            }
            var table = new Dictionary<string, int>();
            for (int code = 0; code < 256; code++) table[((char)code).ToString()] = code;
            int next = 258;
            Write(256);
            string current = string.Empty;
            foreach (byte value in input) {
                string candidate = current + (char)value;
                if (table.ContainsKey(candidate)) {
                    current = candidate;
                    continue;
                }
                Write(table[current]);
                table[candidate] = next++;
                if (next >= (1 << width) - 1 && width < 12) width++;
                current = ((char)value).ToString();
            }
            if (current.Length > 0) Write(table[current]);
            Write(257);
            if (bits > 0) output.Add((byte)(buffer << (8 - bits)));
            return Iso88591.GetString(output.ToArray());
        }
    }
}

/// <summary>Converts through the public save, keeping the refusal report the way the conversion tests inspect it.</summary>
internal sealed record PdfAAttempt(byte[]? Pdf, PdfAConversionReport Report) {
    public bool Succeeded => Pdf is not null;
    public PdfDocument? Value => Pdf is null ? null : PdfDocument.Load(Pdf);
    public PdfDocument RequireValue() => PdfDocument.Load(ToBytes());
    public byte[] ToBytes() => Pdf is null ? throw new PdfAConversionException(Report) : (byte[])Pdf.Clone();
}

internal static class PdfAAttemptExtensions {
    public static PdfAAttempt TryConvertToPdfA(this PdfDocument document, PdfAExportOptions? options = null) {
        using var stream = new MemoryStream();
        try {
            PdfAConversionReport report = document.SaveAsPdfA(stream, options);
            return new PdfAAttempt(stream.ToArray(), report);
        } catch (PdfAConversionException refusal) {
            return new PdfAAttempt(null, refusal.Report);
        }
    }
}
