using OfficeIMO.Pdf;
using OfficeIMO.Studio.Native;

namespace OfficeIMO.Studio.Core.Tests;

/// <summary>Comparing two documents through the engine library: what a reader would call a difference, and what not.</summary>
public sealed class StudioNativeComparisonTests : IDisposable {
    private readonly string _root = Path.Combine(Path.GetTempPath(), "officeimo-native-compare-" + Guid.NewGuid().ToString("N"));

    public StudioNativeComparisonTests() {
        Directory.CreateDirectory(_root);
        StudioNativeEngine.Initialize(Path.Combine(_root, "data"));
    }

    public void Dispose() => Directory.Delete(_root, recursive: true);

    private static global::OfficeIMO.OfficeLength Points(double value) => global::OfficeIMO.OfficeLength.Points(value);

    private string Pages(string name, params string[][] pages) {
        string path = Path.Combine(_root, name);
        PdfDocument.Create(document => {
            foreach (string[] paragraphs in pages)
                document.Page(page => page.Size(Points(400), Points(300)).Content(content => {
                    foreach (string text in paragraphs) content.Item(column => column.Paragraph(p => p.AddText(text)));
                }));
        }).Save(path);
        return path;
    }

    private static async Task<StudioNativeComparison> CompareAsync(string path, string otherPath) {
        using StudioNativeDocument document = await StudioNativeDocument.OpenAsync(path, null, default);
        using StudioNativeDocument other = await StudioNativeDocument.OpenAsync(otherPath, null, default);
        return await document.CompareAsync(other, default);
    }

    private const string First = "The supplier delivers the goods within thirty days of the order.";
    private const string Second = "Either party may end this agreement with written notice.";
    private const string Third = "Invoices are paid by bank transfer to the account named below.";

    [Fact]
    public async Task A_changed_word_is_named_with_its_place_in_both_documents() {
        StudioNativeComparison result = await CompareAsync(Pages("a.pdf", [First, Second]), Pages("b.pdf", [First.Replace("thirty", "sixty"), Second]));

        StudioNativeDifference change = Assert.Single(result.Differences);
        Assert.Equal(("textChanged", 1, 1, "thirty", "sixty"), (change.Kind, change.Page, change.OtherPage, change.Text, change.OtherText));
        StudioNativeRectangle area = Assert.Single(change.Areas);
        Assert.InRange(area.X, 0, 400);
        Assert.InRange(area.Y, 0, 150);
        Assert.InRange(area.Width, 5, 60);
        Assert.Single(change.OtherAreas);
        Assert.True(result.IsTextComplete);
    }

    [Fact]
    public async Task Text_pushed_to_the_next_page_by_an_insertion_is_not_reported_as_changed() {
        string[] clauses = Enumerable.Range(1, 40).Select(number => $"Clause {number} covers subject {number} of this agreement in full detail for both parties.").ToArray();
        string Flow(string name, IEnumerable<string> paragraphs) {
            string path = Path.Combine(_root, name);
            PdfDocument.Create(document => document.Page(page => page.Size(Points(400), Points(300)).Content(content => {
                foreach (string text in paragraphs) content.Item(column => column.Paragraph(p => p.AddText(text)));
            }))).Save(path);
            return path;
        }
        const string added = "A new confidentiality paragraph applies here. It lasts for five years after the end. It binds every subcontractor as well.";
        StudioNativeComparison result = await CompareAsync(Flow("before.pdf", clauses), Flow("after.pdf", clauses.Take(1).Append(added).Concat(clauses.Skip(1))));

        StudioNativeDifference text = Assert.Single(result.Differences, difference => difference.Kind.StartsWith("text", StringComparison.Ordinal));
        Assert.Equal(("textAdded", 1, 1, added), (text.Kind, text.Page, text.OtherPage, text.OtherText));
        Assert.DoesNotContain(result.Differences, difference => difference.Kind is "pageAdded" or "pageRemoved");
    }

    [Fact]
    public async Task Added_removed_and_moved_pages_are_pages_rather_than_text() {
        string three = Pages("three.pdf", [First], [Second], [Third]);
        StudioNativeDifference added = Assert.Single((await CompareAsync(Pages("two.pdf", [First], [Third]), three)).Differences);
        Assert.Equal(("pageAdded", null, 2), (added.Kind, added.Page, added.OtherPage));

        StudioNativeDifference removed = Assert.Single((await CompareAsync(three, Pages("without.pdf", [First], [Third]))).Differences);
        Assert.Equal(("pageRemoved", 2, null), (removed.Kind, removed.Page, removed.OtherPage));

        StudioNativeDifference moved = Assert.Single((await CompareAsync(three, Pages("moved.pdf", [Third], [First], [Second]))).Differences);
        Assert.Equal(("pageMoved", 3, 1), (moved.Kind, moved.Page, moved.OtherPage));
    }

    [Fact]
    public async Task A_drawing_change_is_located_and_unsaved_edits_are_compared() {
        string path = Pages("drawing.pdf", [First]);
        using StudioNativeDocument document = await StudioNativeDocument.OpenAsync(path, null, default);
        using StudioNativeDocument other = await StudioNativeDocument.OpenAsync(path, null, default);
        Assert.Empty((await document.CompareAsync(other, default)).Differences);

        await document.AddAnnotationAsync(new StudioNativeAnnotationRequest("rectangle", 1, new StudioNativeRectangle(200, 180, 100, 50), StrokeWidth: 2), default);
        StudioNativeComparison result = await document.CompareAsync(other, default);

        StudioNativeDifference change = Assert.Single(result.Differences);
        Assert.Equal("appearanceChanged", change.Kind);
        StudioNativeRectangle area = Assert.Single(change.Areas);
        Assert.InRange(area.X, 195, 202);
        Assert.InRange(area.Y, 175, 182);
        Assert.NotEqual(result.Revision, result.OtherRevision);
    }

    private static byte[] Png(byte red) => new global::OfficeIMO.Drawing.OfficeRasterImage(8, 8, global::OfficeIMO.OfficeColor.FromRgb(red, 60, 180))
        .ToBytes(global::OfficeIMO.OfficeImageExportFormat.Png);

    [Fact]
    public async Task An_image_moved_beside_a_text_edit_is_reported_but_one_pushed_by_the_edit_is_not() {
        string Fixed(string name, string word, double left) {
            string path = Path.Combine(_root, name);
            PdfDocument.Create(document => document.Page(page => page.Size(Points(400), Points(300)).Canvas(canvas => canvas
                .Text(word, Points(40), Points(40), Points(200), Points(25)).Image(Png(20), Points(left), Points(150), Points(60), Points(60))))).Save(path);
            return path;
        }
        StudioNativeComparison moved = await CompareAsync(Fixed("left.pdf", "Original", 40), Fixed("right.pdf", "Revised", 200));
        Assert.Equal(["imageMoved", "textChanged"], moved.Differences.Select(difference => difference.Kind).Order(StringComparer.Ordinal));

        string Flow(string name, params string[] before) {
            string path = Path.Combine(_root, name);
            PdfDocument.Create(document => document.Page(page => page.Size(Points(400), Points(400)).Content(content => {
                foreach (string text in before) content.Item(column => column.Paragraph(p => p.AddText(text)));
                content.Image(Png(20), Points(60), Points(60));
                content.Item(column => column.Paragraph(p => p.AddText(Third)));
            }))).Save(path);
            return path;
        }
        StudioNativeComparison pushed = await CompareAsync(Flow("short.pdf", First), Flow("long.pdf", First, Second));
        Assert.Equal("textAdded", Assert.Single(pushed.Differences).Kind);
    }

    [Fact]
    public async Task An_image_change_on_an_edited_page_is_mentioned_when_a_page_is_added_beside_it() {
        string Build(string name, string word, byte red, bool addPage) {
            string path = Path.Combine(_root, name);
            PdfDocument.Create(document => {
                document.Page(page => page.Size(Points(400), Points(300)).Canvas(canvas => canvas
                    .Text(First.Replace("thirty", word), Points(40), Points(40), Points(340), Points(25)).Image(Png(red), Points(40), Points(150), Points(60), Points(60))));
                if (addPage) document.Page(page => page.Size(Points(400), Points(300)).Content(content => content.Item(column => column.Paragraph(p => p.AddText(Second)))));
            }).Save(path);
            return path;
        }
        string before = Build("image-before.pdf", "thirty", 20, false);
        async Task<string[]> Kinds(string name, byte red) =>
            (await CompareAsync(before, Build(name, "sixty", red, true))).Differences.Select(difference => difference.Kind).Order(StringComparer.Ordinal).ToArray();

        Assert.Equal(["appearanceChanged", "pageAdded", "textChanged"], await Kinds("image-changed.pdf", 220));
        Assert.Equal(["pageAdded", "textChanged"], await Kinds("image-kept.pdf", 20));
    }

    [Fact]
    public async Task Content_that_cannot_be_drawn_is_mentioned_beside_other_differences() {
        string Raw(string name, string word, string paint) {
            string content = $"BT /F1 12 Tf 20 100 Td ({word}) Tj ET {paint}", path = Path.Combine(_root, name);
            File.WriteAllText(path, string.Join("\n", "%PDF-1.4", "1 0 obj", "<< /Type /Catalog /Pages 2 0 R >>", "endobj",
                "2 0 obj", "<< /Type /Pages /Count 1 /Kids [3 0 R] >>", "endobj",
                "3 0 obj", "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 180] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>", "endobj",
                "4 0 obj", $"<< /Length {content.Length} >>", "stream", content, "endstream", "endobj",
                "5 0 obj", "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>", "endobj",
                "trailer", "<< /Root 1 0 R /Size 6 >>", "%%EOF", ""), System.Text.Encoding.ASCII);
            return path;
        }
        StudioNativeComparison result = await CompareAsync(Raw("paint-a.pdf", "Original", "UnknownPaint"), Raw("paint-b.pdf", "Revised", "UnknownPaint"));

        Assert.Equal(["textChanged", "unconfirmed"], result.Differences.Select(difference => difference.Kind));

        StudioNativeComparison drawn = await CompareAsync(Raw("paint-c.pdf", "Original", "UnknownPaint"), Raw("paint-d.pdf", "Original", "20 20 40 40 re f UnknownPaint"));
        Assert.Equal(["appearanceChanged", "unconfirmed"], drawn.Differences.Select(difference => difference.Kind).Order(StringComparer.Ordinal));
    }
}
