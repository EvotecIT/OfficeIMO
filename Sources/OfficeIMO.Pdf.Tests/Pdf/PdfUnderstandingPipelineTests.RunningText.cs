using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.PowerPoint;
using OfficeIMO.Pdf.Word;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public partial class PdfUnderstandingPipelineTests {
    private const string HeaderArtifact = "/Artifact << /Type /Pagination /Subtype /Header >> BDC BT /F1 10 Tf 50 760 Td (Company) Tj ET EMC\n";

    [Fact]
    public void HeaderArtifactDrawnByAFormBecomesAWordHeader() {
        byte[] pdf = CreatePages(new[] { "/P << /MCID 0 >> BDC BT /F1 12 Tf 50 600 Td (Body text) Tj ET EMC\n/Fm1 Do\n" }, HeaderArtifact);

        using WordprocessingDocument word = ToWordPackage(pdf);

        Assert.Equal("Company", Assert.Single(word.MainDocumentPart!.HeaderParts, static part => part.Header!.InnerText.Length > 0).Header!.InnerText);
    }

    [Fact]
    public void FormThatIsOnlyDeclaredIsNotReadForArtifacts() {
        byte[] pdf = CreatePages(new[] { "/P << /MCID 0 >> BDC BT /F1 12 Tf 50 600 Td (Do not draw it) Tj ET EMC\n" }, HeaderArtifact + new string(' ', 4096));
        using PdfDocument document = PdfDocument.Load(new MemoryStream(pdf), new PdfLoadOptions { Limits = new PdfReadLimits { MaxPageContentBytes = 1024 } });

        Assert.Equal(0, Assert.Single(document.Read().Pages).OmittedArtifactTextSpanCount);
    }

    [Fact]
    public void VisibleArtifactOverIdenticalInvisibleTextIsStillReportedAsOmitted() {
        string hidden = "/P << /MCID 0 >> BDC BT 3 Tr /F1 10 Tf 50 760 Td (Company) Tj 0 Tr ET EMC\n";
        using PdfDocument document = PdfDocument.Load(new MemoryStream(CreatePages(new[] { hidden + HeaderArtifact })));

        Assert.Equal(1, Assert.Single(document.Read().Pages).OmittedArtifactTextSpanCount);
    }

    [Fact]
    public void HeadersThatDifferOnlyInFormattingEachKeepTheirOwn() {
        string body = "/P << /MCID 0 >> BDC BT /F1 12 Tf 50 600 Td (Body text) Tj ET EMC\n";

        using WordprocessingDocument word = ToWordPackage(CreatePages(new[] { body + HeaderArtifact, body + HeaderArtifact.Replace("/F1", "/F2") }));

        bool[] bold = word.MainDocumentPart!.HeaderParts.Where(static part => part.Header!.InnerText == "Company")
            .Select(static part => part.Header!.Descendants<Bold>().Any()).OrderBy(static value => value).ToArray();
        Assert.Equal(new[] { false, true }, bold);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void BookmarkedLineStaysAHeadingOnAPageFilledWithNotes(bool bookmarked) {
        var content = new System.Text.StringBuilder("/P << /MCID 0 >> BDC BT /F1 12 Tf 50 720 Td (Results) Tj ET EMC\n")
            .Append("/P << /MCID 1 >> BDC BT /F1 12 Tf 50 680 Td (Ordinary body text on the page with a) Tj ET EMC\n")
            .Append("/Reference << /MCID 2 >> BDC BT /F1 7 Tf 270 685 Td (1) Tj ET EMC\n");
        for (int line = 0; line < 12; line++) {
            content.Append("/Note << /MCID 3 >> BDC BT /F1 8 Tf 50 ").Append(300 - line * 10).Append(" Td (Small note text number ").Append((char)('a' + line)).Append(") Tj ET EMC\n");
        }
        using PdfDocument document = PdfDocument.Load(new MemoryStream(CreatePages(new[] { content.ToString() }, bookmarked: bookmarked, note: true)));

        PdfLogicalPage page = Assert.Single(document.Read().Pages);

        Assert.Equal(bookmarked, page.Headings.Any(static heading => heading.Text == "Results"));
    }

    [Fact]
    public void LinkOnAPageSelectedTwiceIsCarriedToBothSlides() {
        byte[] pdf = CreatePages(new[] { "/P << /MCID 0 >> BDC BT /F1 12 Tf 50 600 Td (Open site) Tj ET EMC\n" }, linked: true);
        using PdfDocument document = PdfDocument.Load(new MemoryStream(pdf));

        PdfPowerPointConversionResult result = document.Read().ConvertToPowerPointWithEvidence(new PdfPowerPointExportOptions {
            Mode = PowerPointPdfImportMode.EditableContent,
            ReadOptions = new PdfLoadOptions { PageSelector = OfficePageSelector.From(1, 1) }
        }, CancellationToken.None);
        using OfficeIMO.PowerPoint.PowerPointDocument presentation = result.Value;

        Assert.Equal(2, presentation.Slides.Count);
        Assert.DoesNotContain(result.Warnings, static warning => warning.Code == "pdf-navigation-not-reconstructed");
    }

    private static WordprocessingDocument ToWordPackage(byte[] pdf) {
        using PdfDocument document = PdfDocument.Load(new MemoryStream(pdf));
        using OfficeIMO.Word.WordDocument word = document.ToWord();
        return WordprocessingDocument.Open(new MemoryStream(word.ToBytes()), false);
    }

    /// <summary>Tagged pages whose paragraphs use the content ids in order; /Fm1 draws <paramref name="form"/>.</summary>
    private static byte[] CreatePages(string[] contents, string form = "", bool bookmarked = false, bool note = false, bool linked = false) {
        const string fonts = "/Font << /F1 5 0 R /F2 6 0 R >>";
        var objects = new List<string> {
            "<< /Type /Catalog /Pages 2 0 R /MarkInfo << /Marked true >> /StructTreeRoot 3 0 R" + (bookmarked ? " /Outlines 8 0 R" : "") + " >>",
            string.Empty, string.Empty,
            "<< /Type /XObject /Subtype /Form /BBox [0 0 612 792] /Resources << " + fonts + " >> /Length " + form.Length + " >>\nstream\n" + form + "endstream",
            "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
            "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold >>",
            "<< /Type /Annot /Subtype /Link /Rect [48 596 110 612] /Border [0 0 0] /A << /S /URI /URI (https://officeimo.com/) >> >>",
            "<< /Type /Outlines /First 9 0 R /Last 9 0 R /Count 1 >>",
            "<< /Title (Results) /Parent 8 0 R /Dest [11 0 R /XYZ 50 735 0] >>",
            string.Empty
        };
        var pages = new List<int>();
        var elements = new List<int>();
        var parents = new List<string>();
        foreach (string content in contents) {
            int page = objects.Count + 1;
            pages.Add(page);
            objects.Add("<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << " + fonts + " /XObject << /Fm1 4 0 R >> >> /Contents " +
                (page + 1) + " 0 R /StructParents " + (pages.Count - 1) + (linked ? " /Annots [7 0 R]" : "") + " >>");
            objects.Add("<< /Length " + content.Length + " >>\nstream\n" + content + "endstream");
            var owners = new List<string>();
            for (int id = 0; content.Contains("/MCID " + id + " ", StringComparison.Ordinal); id++) {
                int element = objects.Count + 1;
                elements.Add(element);
                owners.Add(element + " 0 R");
                objects.Add("<< /Type /StructElem /S /" + (note && id == 2 ? "Reference" : note && id == 3 ? "Note" : "P") + " /P 10 0 R /Pg " + page + " 0 R /K " + id + " >>");
            }
            parents.Add((pages.Count - 1) + " [" + string.Join(" ", owners) + "]");
        }
        objects[1] = "<< /Type /Pages /Kids [" + string.Join(" ", pages.Select(static page => page + " 0 R")) + "] /Count " + pages.Count + " >>";
        objects[9] = "<< /Type /StructElem /S /Document /P 3 0 R /K [" + string.Join(" ", elements.Select(static element => element + " 0 R")) + "] >>";
        objects[2] = "<< /Type /StructTreeRoot /K [10 0 R] /ParentTree << /Nums [" +
            string.Join(" ", parents) + "] >> /ParentTreeNextKey " + pages.Count + " >>";
        return BuildClassicPdf(objects.ToArray());
    }
}
