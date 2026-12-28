using System.Runtime.InteropServices;
using System.Text;
using System.Text.Json;
using OfficeIMO.Excel;
using OfficeIMO.Studio.Features.Sharing;
using OfficeIMO.Studio.Native;
using OfficeIMO.Word;

namespace OfficeIMO.Studio.Core.Tests;

public sealed class StudioShareSnapshotTests {
    [Fact]
    public void A_clean_copy_drops_only_what_was_chosen() {
        StudioShareSnapshot file = StudioShareSnapshot.Inspect(CommentedLetter(), "Letter.docx", default);
        Assert.True(Item(file, "comments").Selected);
        Assert.Contains("Alex Morgan", Item(file, "properties").Examples);

        StudioShareCopy copy = file.Clean(["comments"], default);

        Assert.True(copy.IsComplete);
        StudioShareSnapshot after = StudioShareSnapshot.Inspect(copy.Bytes, "Letter.docx", default);
        Assert.DoesNotContain(after.Items, static item => item.Id == "comments");
        Assert.Contains("Alex Morgan", Item(after, "properties").Examples);
        StudioShareOutcome kept = copy.Items.Single(static item => item.Id == "properties");
        Assert.True(kept is { Chosen: false, Kept: > 0 });
        using var stream = new MemoryStream(copy.Bytes);
        using WordDocument letter = WordDocument.Load(stream);
        Assert.Contains(letter.Paragraphs, static paragraph => paragraph.Text.Contains("Dear customer", StringComparison.Ordinal));
    }

    [Fact]
    public void The_suggested_choices_leave_no_author_in_word_and_excel_files() {
        using var workbook = new MemoryStream();
        using (ExcelDocument document = ExcelDocument.Create(workbook)) {
            document.Properties.Author = "Alex Morgan";
            document.AddSheet("Sales").Cell(1, 1).Value("Total");
            document.Save(workbook);
        }
        foreach ((byte[] bytes, string name) in new[] { (CommentedLetter(), "Letter.docx"), (workbook.ToArray(), "Sales.xlsx") }) {
            StudioShareSnapshot file = StudioShareSnapshot.Inspect(bytes, name, default);
            Assert.Contains("Alex Morgan", Item(file, "properties").Examples);
            StudioShareCopy copy = file.Clean(file.Items.Where(static item => item.Selected).Select(static item => item.Id).ToArray(), default);
            Assert.DoesNotContain(StudioShareSnapshot.Inspect(copy.Bytes, name, default).Items,
                static item => item.Examples.Contains("Alex Morgan"));
        }
    }

    [Fact]
    public void Markup_readers_see_on_a_pdf_page_stays_unless_it_is_chosen() {
        const string page = "%PDF-1.4\n1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n2 0 obj\n<< /Type /Pages /Kids [3 0 R] /Count 1 >>\nendobj\n" +
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Annots [4 0 R] >>\nendobj\n" +
            "4 0 obj\n<< /Type /Annot /Subtype /Square /Rect [20 20 80 80] /C [1 0 0] /Contents (Check) /T (Alex Morgan) >>\nendobj\ntrailer\n<< /Root 1 0 R /Size 5 >>\n%%EOF";
        StudioShareSnapshot file = StudioShareSnapshot.Inspect(Encoding.ASCII.GetBytes(page), "Plan.pdf", default);
        Assert.False(Item(file, "comments").Selected);
        Assert.Equal(["Alex Morgan", "Check"], Item(file, "comments").Examples);
        Assert.DoesNotContain(file.Clean(["comments"], default).Items, static item => item is { Id: "comments", Kept: > 0 });
    }

    [Fact]
    public void An_origin_label_on_a_pdf_is_not_a_credential_for_the_whole_file() {
        const string xmp = "<x:xmpmeta xmlns:x='adobe:ns:meta/'><rdf:RDF xmlns:rdf='http://www.w3.org/1999/02/22-rdf-syntax-ns#'>" +
            "<rdf:Description rdf:about='' xmlns:Iptc4xmpExt='http://iptc.org/std/Iptc4xmpExt/2008-02-29/'><Iptc4xmpExt:DigitalSourceType>" +
            "http://cv.iptc.org/newscodes/digitalsourcetype/trainedAlgorithmicMedia</Iptc4xmpExt:DigitalSourceType></rdf:Description></rdf:RDF></x:xmpmeta>";
        string pdf = "%PDF-1.4\n1 0 obj\n<< /Type /Catalog /Pages 2 0 R /Metadata 4 0 R >>\nendobj\n2 0 obj\n<< /Type /Pages /Kids [3 0 R] /Count 1 >>\nendobj\n" +
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] >>\nendobj\n" +
            $"4 0 obj\n<< /Type /Metadata /Subtype /XML /Length {xmp.Length} >>\nstream\n{xmp}\nendstream\nendobj\ntrailer\n<< /Root 1 0 R /Size 5 >>\n%%EOF";

        StudioShareSnapshot file = StudioShareSnapshot.Inspect(Encoding.ASCII.GetBytes(pdf), "Poster.pdf", default);

        Assert.Equal(1, Item(file, "ai-labels").Count);
        Assert.False(file.HasWholeFileCredentials);
    }

    [Fact]
    public void An_author_already_called_Author_counts_as_kept_when_people_were_not_chosen() {
        StudioShareSnapshot file = StudioShareSnapshot.Inspect(CommentedLetter("Author"), "Letter.docx", default);
        int people = Item(file, "people").Count;
        StudioShareOutcome outcome = file.Clean(["custom-properties", "properties"], default).Items.Single(static item => item.Id == "people");
        Assert.True(outcome.Kept > 0 && outcome.Removed < people, outcome.ToString());
    }

    [Fact]
    public void Unknown_files_and_choices_are_refused() {
        Assert.Throws<NotSupportedException>(() => StudioShareSnapshot.Inspect([1], "notes.txt", default));
        StudioShareSnapshot file = StudioShareSnapshot.Inspect(CommentedLetter(), "Letter.docx", default);
        Assert.Throws<ArgumentException>(() => file.Clean([], default));
        Assert.Throws<ArgumentException>(() => file.Clean(["comments", "missing"], default));
        Assert.Throws<ArgumentException>(() => file.Clean(["source-labels"], default));
    }

    [Fact]
    public unsafe void The_native_interface_returns_the_copy_with_its_outcome() {
        delegate* unmanaged<byte*, nuint, byte*, nint, byte**, byte**, int> inspect = &StudioNativeExports.ShareInspectJson;
        delegate* unmanaged<byte*, nuint, byte*, byte*, nint, byte**, nuint*, byte**, byte**, int> clean = &StudioNativeExports.ShareClean;
        delegate* unmanaged<void*, void> free = &StudioNativeExports.Free;
        byte[] source = CommentedLetter();
        byte* json = null;
        byte* error = null;
        byte* output = null;
        nuint size = 0;
        try {
            fixed (byte* bytes = source)
            fixed (byte* name = "Letter.docx\0"u8)
            fixed (byte* chosen = "properties,comments,people\0"u8)
            fixed (byte* unknown = "missing\0"u8) {
                Assert.Equal(StudioNativeAbi.Ok, inspect(bytes, (nuint)source.Length, name, 0, &json, &error));
                using (JsonDocument report = JsonDocument.Parse(Marshal.PtrToStringUTF8((nint)json)!)) {
                    Assert.Contains(report.RootElement.GetProperty("items").EnumerateArray(), static item => item.GetProperty("id").GetString() == "comments");
                }
                free(json);
                json = null;
                Assert.Equal(StudioNativeAbi.Ok, clean(bytes, (nuint)source.Length, name, chosen, 0, &output, &size, &json, &error));
                using JsonDocument result = JsonDocument.Parse(Marshal.PtrToStringUTF8((nint)json)!);
                Assert.True(result.RootElement.GetProperty("complete").GetBoolean());
                byte[] copy = new ReadOnlySpan<byte>(output, checked((int)size)).ToArray();
                Assert.DoesNotContain(StudioShareSnapshot.Inspect(copy, "Letter.docx", default).Items, static item => item.Id == "comments");
                free(output);
                free(json);
                output = null;
                json = null;
                Assert.Equal(StudioNativeAbi.InvalidArgument, clean(bytes, (nuint)source.Length, name, unknown, 0, &output, &size, &json, &error));
                Assert.True(output == null && size == 0 && json == null && error != null);
            }
        } finally {
            free(output);
            free(json);
            free(error);
        }
    }

    private static StudioShareItem Item(StudioShareSnapshot file, string id) => file.Items.Single(item => item.Id == id);

    private static byte[] CommentedLetter(string reviewer = "Alex Morgan") {
        using var stream = new MemoryStream();
        using (WordDocument document = WordDocument.Create(stream)) {
            document.Properties.Author = "Alex Morgan";
            document.AddParagraph("Dear customer").AddComment("Check the price first", reviewer, "AM");
            document.Save(stream);
        }
        return stream.ToArray();
    }
}
