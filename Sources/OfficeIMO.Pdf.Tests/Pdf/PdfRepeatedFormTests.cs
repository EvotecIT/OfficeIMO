using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfRepeatedFormTests {
    [Fact]
    public void FormsThatMultiplyToATrillionDrawsAreReadAndOnlyRenderingIsRefused() {
        // Twelve levels of forms, each drawing the next one ten times, and a rectangle at the end.
        var forms = new List<string>();
        for (int level = 0; level < 12; level++) {
            forms.Add(Form(string.Concat(Enumerable.Repeat("/F Do ", 10)), "/Resources << /XObject << /F " + (6 + level) + " 0 R >> >>"));
        }
        forms.Add(Form("0 0 9 9 re f"));
        PdfDocument document = PdfDocument.Load(Build("/F Do", "/XObject << /F 5 0 R >>", forms));

        Assert.Equal(string.Empty, document.ExtractText().Trim());
        Assert.Empty(document.Images.Extract());
        Assert.Single(document.Read().Pages);
        OfficeLimitExceededException refused = Assert.Throws<OfficeLimitExceededException>(() => document.Render.Drawing(1));
        Assert.Equal(nameof(PdfReadLimits.MaxPageContentBytes), refused.LimitName);
    }

    [Fact]
    public void ARepeatedFormKeepsItsNestedTextAndImagesForEveryDraw() {
        const string pageResources = "/XObject << /Outer 5 0 R /Inner 6 0 R /Shape 7 0 R /Im 8 0 R >> /Font << /F1 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >>";
        // The outer form has no resources of its own, so its names are looked up in the page's.
        PdfDocument document = PdfDocument.Load(Build(
            "/Shape Do /Shape Do q /Outer Do Q q 1 0 0 1 0 40 cm /Outer Do Q q 1 0 0 1 0 80 cm /Outer Do Q",
            pageResources,
            new[] {
                Form("/Shape Do /Inner Do"),
                Form("BT /F1 12 Tf 10 10 Td (Seen) Tj ET q 5 0 0 5 60 10 cm /Im Do Q"),
                Form("0 0 9 9 re f"),
                "<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceGray /BitsPerComponent 8 /Length 1 >>\nstream\nA\nendstream"
            }));

        Assert.Equal(3, document.ExtractText().Split(new[] { "Seen" }, StringSplitOptions.None).Length - 1);
        Assert.Equal(3, document.Images.GetPlacements().Count);
    }

    [Fact]
    public void AFormThatIsOnlyReachedThroughACycleDoesNotStopThePageFromBeingDrawn() {
        // The first form has no resources, so inside the second form its name X would lead to the large forms. It is
        // already being drawn there and is not drawn again, which leaves nothing on the page but the two forms.
        var forms = new List<string> {
            Form("/X Do"),
            Form("/A Do", "/Resources << /XObject << /A 5 0 R /X 7 0 R >> >>")
        };
        for (int level = 0; level < 9; level++) {
            forms.Add(Form(string.Concat(Enumerable.Repeat("/F Do ", 10)), "/Resources << /XObject << /F " + (8 + level) + " 0 R >> >>"));
        }
        forms.Add(Form("0 0 9 9 re f"));
        PdfDocument document = PdfDocument.Load(Build(
            string.Concat(Enumerable.Repeat("/A Do ", 4200)), "/XObject << /A 5 0 R /X 6 0 R >>", forms));

        Assert.Empty(document.Render.Drawing(1).Elements);
    }

    [Theory]
    [InlineData("/A Do", true)]
    // The second form is also drawn directly, where the first one is not active and does lead to the unreadable form.
    [InlineData("/A Do /B Do", false)]
    public void AnUnreadableFormBlocksThePageOnlyWhereItCanBeReached(string content, bool readable) {
        byte[] pdf = Build(content, "/XObject << /A 5 0 R /B 6 0 R /X 6 0 R >>", new[] {
            Form("/X Do"),
            Form("/A Do", "/Resources << /XObject << /A 5 0 R /X 7 0 R >> >>"),
            Form("0 0 9 9 re f", "/Filter /UnknownDecode")
        });

        Assert.Equal(readable, PdfInspector.Preflight(pdf).ReadBlockers.Count == 0);
    }

    [Fact]
    public void FormsInMarkedContentWithInvalidOperandsDoNotCountTowardsTheContentLimit() {
        // The reader hides content marked with operands it cannot read, so the large forms are never drawn.
        var forms = new List<string> { Form("0 0 9 9 re f") };
        for (int level = 0; level < 9; level++) {
            forms.Add(Form(string.Concat(Enumerable.Repeat("/F Do ", 10)), "/Resources << /XObject << /F " + (7 + level) + " 0 R >> >>"));
        }
        forms.Add(Form("0 0 9 9 re f"));
        PdfDocument document = PdfDocument.Load(Build(
            "/OC +- BDC /F Do EMC " + string.Concat(Enumerable.Repeat("/A Do ", 4200)),
            "/XObject << /A 5 0 R /F 6 0 R >>", forms));

        Assert.Equal(4200, document.Render.Drawing(1).Elements.Count);
    }

    [Theory]
    [InlineData("/A Do", false)]
    [InlineData("/A Do /B Do", true)]
    public void HiddenPrintContentCountsOnlyWhereItCanBeReached(string content, bool reached) {
        string[] forms = {
            Form("/X Do"),
            Form("/A Do", "/Resources << /XObject << /A 5 0 R /X 7 0 R >> >>"),
            Form("/OC /Hidden BDC 0 0 9 9 re f EMC", "/Resources << /Properties << /Hidden 8 0 R >> >>"),
            "<< /Type /OCG /Name (Hidden) /Usage << /Print << /PrintState /OFF >> >> >>"
        };
        PdfDocument document = PdfDocument.Load(PrintLayerPdf(content, "/XObject << /A 5 0 R /B 6 0 R /X 6 0 R >>", forms));

        Assert.Equal(reached, ReportsHiddenPrintContent(document));
    }

    [Fact]
    public void HiddenPrintContentIsFoundAfterACycleWasReadWithoutIt() {
        // Inside /X, reading /B stops at /A and /A stops at /X. Drawn from the page, /B leads to /X with the names of /A.
        string[] forms = {
            Form("/A Do /H Do"),
            Form("/B Do /X Do", "/Resources << /XObject << /B 7 0 R /X 5 0 R /H 8 0 R >> >>"),
            Form("/A Do", "/Resources << /XObject << /A 6 0 R >> >>"),
            Form("/OC /Hidden BDC 0 0 9 9 re f EMC", "/Resources << /Properties << /Hidden 10 0 R >> >>"),
            Form("0 0 9 9 re f"),
            "<< /Type /OCG /Name (Hidden) /Usage << /Print << /PrintState /OFF >> >> >>"
        };

        Assert.True(ReportsHiddenPrintContent(PdfDocument.Load(PrintLayerPdf(
            "/X Do /B Do", "/XObject << /X 5 0 R /A 6 0 R /B 7 0 R /H 9 0 R >>", forms))));
    }

    [Fact]
    public void FormsThatAllDrawEachOtherAreReadOnceWhenLookingForHiddenPrintContent() {
        string names = "/XObject << " + string.Join(" ", Enumerable.Range(5, 8).Select(static number => "/F" + number + " " + number + " 0 R")) + " >>";
        string draws = string.Join(" ", Enumerable.Range(5, 8).Select(static number => "/F" + number + " Do"));
        string[] forms = Enumerable.Repeat(Form(draws, "/Resources << " + names + " >>"), 8)
            .Append("<< /Type /OCG /Name (Hidden) /Usage << /Print << /PrintState /OFF >> >> >>").ToArray();
        // Following every order in which the forms can be nested reads about 5 MB.
        var options = new PdfLoadOptions { Limits = new PdfReadLimits { MaxPageContentBytes = 100_000 } };

        Assert.False(ReportsHiddenPrintContent(PdfDocument.Load(PrintLayerPdf(draws, names, forms), options)));
    }

    [Fact]
    public void ManyTinyFormsDrawnFromInsideOtherFormsReachTheContentLimit() {
        // Six forms of about 60 bytes that each draw the next one ten times make a million draws, far below the limit in bytes.
        static PdfDocument Tree(int levels) {
            string draws = string.Join(" ", Enumerable.Repeat("/Next Do", 10));
            string[] forms = Enumerable.Range(0, levels).Select(level => level == levels - 1
                ? Form("0 0 5 5 re f")
                : Form(draws, "/Resources << /XObject << /Next " + (level + 6) + " 0 R >> >>")).ToArray();
            return PdfDocument.Load(Build(draws, "/XObject << /Next 5 0 R >>", forms));
        }

        Assert.Equal(1000, Tree(3).Render.Drawing(1).Elements.Count);
        OfficeLimitExceededException exceeded = Assert.Throws<OfficeLimitExceededException>(() => Tree(6).Render.Drawing(1));
        Assert.Equal(nameof(PdfReadLimits.MaxPageContentBytes), exceeded.LimitName);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void DrawsFromRepeatedMasksAndAnnotationsReachTheContentLimit(bool useMask) {
        // One stream with 500 draws, used again and again. The bytes add up to far less than the limit.
        static PdfDocument Page(bool useMask, int uses) {
            const string empty = "/Resources << /XObject << /Empty 6 0 R >> >>";
            string draws = string.Concat(Enumerable.Repeat("/Empty Do ", 500));
            // Each use of the mask has its own position, so it is drawn again.
            string content = useMask
                ? string.Concat(Enumerable.Range(0, uses).Select(static index => "q 1 0 0 1 " + index + " 0 cm /Mask gs 0 0 5 5 re f Q "))
                : "0 0 5 5 re f";
            string resources = useMask ? "/ExtGState << /Mask << /SMask << /S /Luminosity /G 5 0 R >> >> >>" : string.Empty;
            string annotations = useMask ? string.Empty : "/Annots [" + string.Concat(Enumerable.Repeat("7 0 R ", uses)) + "]";
            byte[] pdf = Build(content, resources, new[] {
                Form(draws, useMask ? "/Group << /S /Transparency /CS /DeviceGray >> " + empty : empty),
                Form("n"),
                "<< /Type /Annot /Subtype /Stamp /F 4 /Rect [0 0 200 200] /AP << /N 5 0 R >> >>"
            }, annotations);
            return PdfDocument.Load(pdf, new PdfLoadOptions { Limits = new PdfReadLimits { MaxPageContentBytes = 8 * 1024 * 1024 } });
        }

        Assert.NotEmpty(Page(useMask, 4).Render.Drawing(1).Elements);
        OfficeLimitExceededException exceeded = Assert.Throws<OfficeLimitExceededException>(() => Page(useMask, 40).Render.Drawing(1));
        Assert.Equal(nameof(PdfReadLimits.MaxPageContentBytes), exceeded.LimitName);
    }

    [Fact]
    public void SavedStatesOfAPatternDoNotCountAgainstThePageSizeCheck() {
        static string Saves(int count) => string.Concat(Enumerable.Repeat("q ", count));
        static string Restores(int count) => string.Concat(Enumerable.Repeat("Q ", count));
        string cell = Saves(600) + string.Concat(Enumerable.Repeat("/Empty Do ", 4200)) + Restores(600) + "0 0 5 5 re f";
        PdfDocument document = PdfDocument.Load(Build(
            Saves(450) + Restores(450) + "/Pattern cs /Cell scn 0 0 100 100 re f",
            "/Pattern << /Cell 5 0 R >>",
            new[] {
                "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 " +
                "/Resources << /XObject << /Empty 6 0 R >> >> /Length " + cell.Length + " >>\nstream\n" + cell + "\nendstream",
                Form("n")
            }));

        Assert.NotEmpty(document.Render.Drawing(1).Elements);
    }

    [Theory]
    [InlineData(5, PdfReadBlockerKind.UnsupportedContentStreamFilter)]
    [InlineData(1001, PdfReadBlockerKind.ContentStreamDecodeFailure)]
    public void PreflightNeverPassesAPageWhoseFormsCouldNotAllBeInspected(int repeats, PdfReadBlockerKind expected) {
        // /A takes /X from whoever draws it: the page's /X draws /A again, and there /X is the form with the unknown filter.
        string names = string.Concat(Enumerable.Range(0, repeats).Select(static index => "/A" + index + " 5 0 R "));
        string draws = string.Concat(Enumerable.Range(0, repeats).Select(static index => "/A" + index + " Do "));
        byte[] pdf = Build(draws + "/X Do", "/XObject << " + names + "/X 6 0 R >>", new[] {
            Form("/X Do"),
            Form("/A Do", "/Resources << /XObject << /A 5 0 R /X 7 0 R >> >>"),
            Form("n", "/Filter /UnknownDecode")
        });

        PdfDocumentPreflight preflight = PdfInspector.Preflight(pdf);

        Assert.False(preflight.CanRead);
        Assert.Contains(preflight.ReadBlockers, blocker => blocker.Kind == expected);
    }

    [Fact]
    public void ARepeatedFormIsDrawnLikeSeparateCopiesOfIt() {
        const string states = "/ExtGState << /Multiply << /BM /Multiply /ca .5 >> /Normal << /BM /Normal /ca 1 >> >>";
        const string font = "/Font << /F1 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >>";
        string[] symbols = {
            Form("0 0 9 9 re f"),
            Form("/Multiply gs 0 0 9 9 re f", "/Resources << " + states + " >>"),
            Form("BT /F1 9 Tf (Ab) Tj ET", "/Resources << " + font + " >>"),
            Form("0 0 9 9 re f 4 4 9 9 re f", "/Group << /S /Transparency /I true >>"),
            Form("q 1 0 0 1 3 3 cm /Next Do Q 0 0 2 2 re f", "/Resources << /XObject << /Next 6 0 R >> >>"),
            Form("1 0 0 1 5 5 cm q Q"),
        };
        // Each symbol is drawn in every place, and the places change the blend mode, the clip and the color between draws.
        string[] places = {
            "1 0 0 1 10 10 cm", "1 0 0 rg 2 0 0 2 40 10 cm", "1 0 0 1 900 10 cm", "/Multiply gs 1 0 0 1 80 10 cm",
            "0 0 1 rg 1 0 0 1 -5 100 cm", "120 10 5 5 re W n 1 0 0 1 120 10 cm", ".7 .7 -.7 .7 150 60 cm"
        };
        var content = new StringBuilder();
        int draws = 0;
        foreach (string place in places) {
            for (int symbol = 0; symbol < symbols.Length; symbol++) content.Append("q ").Append(place).Append(" /D").Append(draws++).Append(" Do Q ");
            content.Append(draws % 4 == 0 ? "/Multiply gs " : "/Normal gs ");
        }

        string Draw(bool copies) {
            IEnumerable<string> names = Enumerable.Range(0, draws).Select(draw => "/D" + draw + " " + (5 + (copies ? draw : draw % symbols.Length)) + " 0 R");
            IEnumerable<string> objects = Enumerable.Range(0, copies ? draws : symbols.Length).Select(draw => symbols[draw % symbols.Length]);
            PdfReadDocument document = PdfReadDocument.Open(Build(content.ToString(), "/XObject << " + string.Join(" ", names) + " >> " + states, objects));
            return OfficeIMO.Drawing.OfficeDrawingSvgExporter.ToSvg(document.Pages[0].ToDrawing());
        }

        Assert.Equal(Draw(copies: true), Draw(copies: false));
    }

    // The comment makes a form large enough for its paths to be shared after a few draws.
    [Theory]
    [InlineData("", "", true)]
    [InlineData("/Pattern cs /Shade scn 20 0 9 9 re f ", "/Pattern << /Shade << /PatternType 2 /Shading << /ShadingType 2 /ColorSpace /DeviceRGB " +
        "/Coords [0 0 40 0] /Function << /FunctionType 2 /Domain [0 1] /C0 [1 0 0] /C1 [0 0 1] /N 1 >> >> >> >>", false)]
    public void AFormRepeatedManyTimesSharesItsPathsAndLooksLikeSeparateCopies(string more, string resources, bool shares) {
        var paths = new StringBuilder("%").Append('x', 100_000).Append('\n').Append(more).Append(".5 w ");
        for (int index = 0; index < 20; index++) paths.Append(index % 5 * 4).Append(' ').Append(index / 5 * 4).Append(index % 3 == 0 ? " 3 3 re B " : " 2 3 re f ");
        string symbol = Form(paths.ToString(), "/Resources << " + resources + " >>");
        const string states = "/ExtGState << /Multiply << /BM /Multiply >> /Half << /ca .5 >> >>";
        // The page changes the color, opacity, blend mode, clip and scale between draws, and places some partly outside.
        string[] places = {
            "", "1 0 0 rg ", "/Half gs ", "/Multiply gs 0 1 0 rg ", "-8 -8 14 12 re W n ", "0 0 12 6 re 4 2 4 2 re W* n ", "2 0 0 2 0 0 cm "
        };
        var content = new StringBuilder(".9 .9 .6 rg 0 0 200 100 re f 0 g ");
        const int draws = 60;
        for (int draw = 0; draw < draws; draw++) {
            content.Append("q 1 0 0 1 ").Append(draw % 10 * 21 - 6).Append(' ').Append(draw / 10 * 34 - 5).Append(" cm ")
                .Append(places[draw % places.Length]).Append("/D").Append(draw).Append(" Do Q ");
        }

        OfficeIMO.Drawing.OfficeDrawing Draw(bool copies) {
            IEnumerable<string> names = Enumerable.Range(0, draws).Select(draw => "/D" + draw + " " + (5 + (copies ? draw : 0)) + " 0 R");
            return PdfReadDocument.Open(Build(content.ToString(), "/XObject << " + string.Join(" ", names) + " >> " + states,
                Enumerable.Repeat(symbol, copies ? draws : 1))).Pages[0].ToDrawing();
        }

        OfficeIMO.Drawing.OfficeDrawing repeated = Draw(copies: false);
        Assert.Equal(OfficeIMO.Drawing.OfficeDrawingRasterRenderer.ToPng(Draw(copies: true), 2D), OfficeIMO.Drawing.OfficeDrawingRasterRenderer.ToPng(repeated, 2D));
        OfficeIMO.Drawing.OfficeDrawing[] shared = repeated.Clone().Elements.OfType<OfficeIMO.Drawing.OfficeDrawingGroup>()
            .Where(static group => group.InnerDrawing.Elements.Count >= 20).Select(static group => group.InnerDrawing).ToArray();
        Assert.Equal(shares, shared.Length > 20);
        Assert.True(shared.Distinct().Count() <= places.Length);
    }

    [Fact]
    public void EveryDrawOfAFormCountsAsSixteenContentOperations() {
        // Ten operations are left over for the transform the reader puts around a page.
        static PdfDocument Page(int draws) => PdfDocument.Load(
            Build(string.Concat(Enumerable.Repeat("/F Do ", draws)), "/XObject << /F 5 0 R >>", new[] { Form("0 0 9 9 re f") }),
            new PdfLoadOptions { Limits = new PdfReadLimits { MaxContentOperations = 1610 } });

        Assert.Equal(100, Page(100).Render.Drawing(1).Elements.Count);
        foreach (Action<PdfDocument> read in new Action<PdfDocument>[] {
            static document => document.Render.Drawing(1), static document => document.ExtractText(), static document => document.Images.GetPlacements()
        }) {
            OfficeLimitExceededException exceeded = Assert.Throws<OfficeLimitExceededException>(() => read(Page(101)));
            Assert.Equal(nameof(PdfReadLimits.MaxContentOperations), exceeded.LimitName);
        }
    }

    [Fact]
    public void FormDrawsCountWhicheverReadOfThePageComesFirst() {
        // A page keeps the operations of its first read for later ones, and the first read may not have counted draws.
        PdfReadPage Page(int draws) => PdfReadDocument.Open(
            Build(string.Concat(Enumerable.Repeat("/F Do ", draws)), "/XObject << /F 5 0 R >>", new[] { Form("0 0 9 9 re f") }),
            new PdfLoadOptions { Limits = new PdfReadLimits { MaxContentOperations = 1610 } }).Pages[0];
        var reads = new Action<PdfReadPage>[] {
            static page => page.ToDrawing(), static page => page.GetTextSpans(), static page => page.GetImagePlacements(),
            static page => page.GetIdentityVisualPrimitives(), static page => page.GetIdentityGraphicsEffectTransitions(), static page => page.GetTextlessPageMarkedContent(static () => { }, default)
        };

        foreach (Action<PdfReadPage> first in reads) {
            foreach (Action<PdfReadPage> second in reads.Take(3)) {
                PdfReadPage allowed = Page(100), refused = Page(101);
                first(allowed);
                second(allowed);
                Record.Exception(() => first(refused));
                OfficeLimitExceededException exceeded = Assert.Throws<OfficeLimitExceededException>(() => second(refused));
                Assert.Equal(nameof(PdfReadLimits.MaxContentOperations), exceeded.LimitName);
            }
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void FlattenedAppearancesCanBeReadUnderATightSourceLimit(bool fields) {
        const int count = 10;
        PdfDocument source = AppearancesPdf(count, fields, maxContentOperations: 30, Form("0 0 200 200 re f"));

        PdfDocument flattened = source.Edited(copy => Flatten(copy, fields));

        Assert.Equal(count + 1, flattened.Render.Drawing(1).Elements.Count);
        Assert.Empty(flattened.ExtractText().Trim());
        Assert.True(flattened.ReadOptions.Limits.MaxContentOperations < 300);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void FlatteningCountsTheFormDrawsOfARetainedAppearance(bool fields) {
        PdfDocument Source(int draws) => AppearancesPdf(1, fields, maxContentOperations: 80,
            Form(string.Concat(Enumerable.Repeat("/G Do ", draws)), "/Resources << /XObject << /G 7 0 R >> >>"), Form("0 0 200 200 re f"));

        PdfDocument flattened = Source(5).Edited(copy => Flatten(copy, fields));
        Assert.Equal(6, flattened.Render.Drawing(1).Elements.Count);
        Assert.Empty(flattened.ExtractText().Trim());

        // Flattened, this appearance would be page content that no longer fits the limit.
        PdfDocument refused = Source(6);
        Assert.Empty(refused.ExtractText().Trim());
        byte[] original = refused.ToBytes();
        OfficeLimitExceededException exceeded = Assert.Throws<OfficeLimitExceededException>(() => Flatten(refused, fields));
        Assert.Equal(nameof(PdfReadLimits.MaxContentOperations), exceeded.LimitName);
        Assert.Equal(original, refused.ToBytes());
    }

    private static void Flatten(PdfDocument document, bool fields) {
        if (fields) document.Forms.Flatten(); else document.Annotations.Flatten();
    }

    /// <summary>A page with one rectangle and annotations or fields that share the first of the forms as their appearance.</summary>
    private static PdfDocument AppearancesPdf(int count, bool fields, int maxContentOperations, params string[] forms) {
        string references = string.Join(" ", Enumerable.Range(5, count).Select(static number => number + " 0 R"));
        string kind = fields ? "/Subtype /Widget /FT /Tx /T (Field{0})" : "/Subtype /Stamp";
        IEnumerable<string> objects = Enumerable.Range(0, count)
            .Select(index => "<< /Type /Annot " + kind.Replace("{0}", index.ToString()) + " /F 4 /P 3 0 R /Rect [" + index * 15 + " 10 " + (index * 15 + 10) + " 20] /AP << /N " + (5 + count) + " 0 R >> >>")
            .Concat(forms);
        return PdfDocument.Load(
            Build("0 0 9 9 re f", "", objects, "/Annots [" + references + "]", fields ? "/AcroForm << /Fields [" + references + "] >>" : ""),
            new PdfLoadOptions { Limits = new PdfReadLimits { MaxContentOperations = maxContentOperations } });
    }

    private static byte[] PrintLayerPdf(string content, string resources, string[] objects) {
        string layer = "[" + (objects.Length + 4) + " 0 R]";
        return PdfProductionPreflightTests.RawPrintLayerPdf(content, resources,
            string.Join("\n", objects.Select(static (item, index) => (index + 5) + " 0 obj\n" + item + "\nendobj")), layer, layer, size: objects.Length + 5);
    }

    private static bool ReportsHiddenPrintContent(PdfDocument document) =>
        document.Proof.PreflightProduction().Findings.Any(static finding => finding.Kind == PdfProductionFindingKind.UninspectableFont);

    [Fact]
    public void ANestedFormStartsWithItsOwnSavedStatesWhenThePageSizeIsCounted() {
        string saves = string.Concat(Enumerable.Repeat("q ", 600)), restores = string.Concat(Enumerable.Repeat("Q ", 600));
        PdfDocument document = PdfDocument.Load(Build(
            "/Outer Do " + string.Concat(Enumerable.Repeat("/Shape Do ", 4200)),
            "/XObject << /Outer 5 0 R /Inner 6 0 R /Shape 7 0 R >>",
            new[] { Form(saves + "/Inner Do " + restores), Form(saves + "0 0 9 9 re f " + restores), Form("0 0 9 9 re f") }));

        Assert.Equal(4201, document.Render.Drawing(1).Elements.Count);
    }

    [Theory]
    [InlineData("/Darker gs /F Do")]
    [InlineData("[3 1 7] 2 d /F Do")]
    public void AGroupKeepsItsColorSpaceAfterARestoreWithoutASave(string pageContent) {
        const string Tint = "/DeviceRGB << /FunctionType 2 /Domain [0 1] /C0 [1 1 1] /C1 [0 1 0] /N 1 >>]";
        // The restore has nothing to undo, so the fill still uses the color chosen before it.
        byte[] pdf = Build(pageContent, "/ExtGState << /Darker << /BM /Multiply >> >> /XObject << /F 5 0 R >>",
            new[] {
                Form("/Spot cs 1 scn Q 0 0 200 200 re f", "/Group << /S /Transparency /I true >> /Resources << /ColorSpace << /Spot [/Separation /Spot " + Tint + " >> >>")
            });

        OfficeRasterImage image = OfficeDrawingRasterRenderer.Render(PdfReadDocument.Open(pdf).Pages[0].ToDrawing(), background: OfficeColor.White);

        Assert.Equal(OfficeColor.FromRgb(0, 255, 0), image.GetPixel(100, 100));
    }

    private static string Form(string content, string entries = "") =>
        "<< /Type /XObject /Subtype /Form /BBox [0 0 200 200] " + entries + " /Length " + content.Length + " >>\nstream\n" + content + "\nendstream";

    private static byte[] Build(string content, string resources, IEnumerable<string> objects, string pageEntries = "", string catalogEntries = "") {
        var bodies = new List<string> {
            "<< /Type /Catalog /Pages 2 0 R " + catalogEntries + " >>",
            "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Contents 4 0 R /Resources << " + resources + " >> " + pageEntries + " >>",
            "<< /Length " + content.Length + " >>\nstream\n" + content + "\nendstream"
        };
        bodies.AddRange(objects);
        var pdf = new StringBuilder("%PDF-1.7\n");
        var offsets = new List<int>();
        for (int index = 0; index < bodies.Count; index++) {
            offsets.Add(pdf.Length);
            pdf.Append(index + 1).Append(" 0 obj\n").Append(bodies[index]).Append("\nendobj\n");
        }
        int xref = pdf.Length;
        pdf.Append("xref\n0 ").Append(bodies.Count + 1).Append("\n0000000000 65535 f \n");
        foreach (int offset in offsets) pdf.Append(offset.ToString("D10")).Append(" 00000 n \n");
        pdf.Append("trailer\n<< /Size ").Append(bodies.Count + 1).Append(" /Root 1 0 R >>\nstartxref\n").Append(xref).Append("\n%%EOF\n");
        return Encoding.ASCII.GetBytes(pdf.ToString());
    }
}
