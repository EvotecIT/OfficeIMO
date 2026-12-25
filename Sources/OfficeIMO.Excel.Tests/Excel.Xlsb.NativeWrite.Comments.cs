using OfficeIMO.Excel;
using OfficeIMO.Excel.Xlsb.Biff12;
using Reader = OfficeIMO.Excel.Xlsb.Read.XlsbWorksheetCommentReader;
using System.IO.Compression;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Legacy cell comments (notes) written, read and rewritten by the native XLSB writers.</summary>
public sealed class ExcelXlsbCommentTests {
    private const string CommentsPart = "xl/comments1.bin";
    private const string VmlPart = "xl/drawings/vmlDrawing1.vml";

    [Fact]
    public void Comments_from_several_authors_survive_native_xlsb_save() {
        byte[] xlsx = CreateXlsx(document => {
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Value("Value");
            sheet.AddComment("B2", "Check this total", "Alice");
            sheet.AddComment("D5", "Line one\nLine two", "Bob");
            sheet.AddComment("A10", "Second note", "Alice");
            document.AddSheet("Empty").Cell(1, 1).Value(1);
        });

        byte[] xlsb = SaveAsXlsb(xlsx);

        Assert.True(PackageEntries.Exists(xlsb, CommentsPart));
        Assert.True(PackageEntries.Exists(xlsb, VmlPart));
        using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(xlsb));
        Assert.Equal(
            new[] { "B2|Alice|Check this total", "D5|Bob|Line one\nLine two", "A10|Alice|Second note" },
            reloaded["Data"].GetComments().Select(comment => comment.CellReference + "|" + comment.Author + "|" + comment.Text));
        Assert.Empty(reloaded["Empty"].GetComments());
    }

    [Fact]
    public void Plain_comment_text_without_runs_survives_native_xlsb_save() {
        byte[] xlsx = SdkPackageSnapshot.Edit(
            CreateXlsx(document => document.AddSheet("Data").AddComment("B2", "placeholder", "Alice")),
            package => {
                // SpreadsheetML also allows comment text as a single <t> without formatting runs.
                var text = SingleCommentList(package)
                    .Elements<DocumentFormat.OpenXml.Spreadsheet.Comment>().Single().CommentText!;
                text.RemoveAllChildren();
                text.Append(new DocumentFormat.OpenXml.Spreadsheet.Text("Plain note"));
            });

        using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(SaveAsXlsb(xlsx)));

        ExcelCommentInfo comment = Assert.Single(reloaded["Data"].GetComments());
        Assert.Equal("B2|Alice|Plain note", comment.CellReference + "|" + comment.Author + "|" + comment.Text);
    }

    [Fact]
    public void Formatted_comment_runs_survive_native_xlsb_save() {
        byte[] xlsx = CreateXlsx(document => {
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.AddComment("C3", new[] {
                new ExcelRichTextRun("Warning: ") { Bold = true },
                new ExcelRichTextRun("check "),
                new ExcelRichTextRun("inputs") { Italic = true, FontFamily = "Tahoma" },
            }, "Reviewer");
        });

        byte[] xlsb = SaveAsXlsb(xlsx);

        using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(xlsb));
        ExcelCommentInfo comment = Assert.Single(reloaded["Data"].GetComments());
        Assert.Equal("Warning: check inputs", comment.Text);
        Assert.Equal(new[] { "Warning: ", "check ", "inputs" }, comment.RichTextRuns.Select(run => run.Text));
        Assert.True(comment.RichTextRuns[0].Bold);
        Assert.False(comment.RichTextRuns[1].Bold);
        Assert.False(comment.RichTextRuns[1].Italic);
        Assert.True(comment.RichTextRuns[2].Italic);
        Assert.Equal("Tahoma", comment.RichTextRuns[2].FontFamily);
    }

    [Fact]
    public void Saving_a_loaded_xlsb_with_a_cell_edit_copies_its_comment_parts() {
        byte[] source = SaveAsXlsb(CreateXlsx(document => {
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Value("Before");
            sheet.AddComment("B2", "Keep me", "Alice");
        }));

        byte[] edited;
        using (ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(source))) {
            loaded["Data"].Cell(1, 1).Value("After");
            edited = loaded.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
        }

        Assert.Equal(PackageEntries.ReadBytes(source, CommentsPart), PackageEntries.ReadBytes(edited, CommentsPart));
        Assert.Equal(PackageEntries.ReadBytes(source, VmlPart), PackageEntries.ReadBytes(edited, VmlPart));
        using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(edited));
        Assert.True(reloaded["Data"].TryGetCellText(1, 1, out string? a1));
        Assert.Equal("After", a1);
        Assert.Equal("Keep me", Assert.Single(reloaded["Data"].GetComments()).Text);
    }

    [Fact]
    public void Editing_comments_of_a_loaded_xlsb_rewrites_its_comment_parts() {
        byte[] source = SaveAsXlsb(CreateXlsx(document => {
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.AddComment("B2", "Original", "Alice");
            sheet.AddComment("C3", "Unchanged", "Bob");
        }));

        var guid = new Guid("1b019023-c812-4e84-b157-230aeacf0ac6");
        source = SetFirstNativeNoteIdentity(source, guid);

        byte[] edited;
        using (ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(source))) {
            loaded["Data"].AddComment("B2", "Revised", "Carol");
            loaded["Data"].AddComment("E7", "Added", "Bob");
            edited = loaded.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
        }

        using var native = new MemoryStream(PackageEntries.ReadBytes(edited, CommentsPart), writable: false);
        XlsbRecord note = Assert.Single(XlsbRecordReader.ReadAll(native), record => record.Type == Reader.BrtBeginComment
            && BitConverter.ToUInt32(record.Data, 4) == 1U && BitConverter.ToUInt32(record.Data, 12) == 1U);
        Assert.Equal(guid.ToByteArray(), note.Data.Skip(20).Take(16).ToArray());
        Assert.NotEqual(PackageEntries.ReadBytes(source, CommentsPart), PackageEntries.ReadBytes(edited, CommentsPart));
        using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(edited));
        Assert.Equal(
            new[] { "C3|Bob|Unchanged", "B2|Carol|Revised", "E7|Bob|Added" },
            reloaded["Data"].GetComments().Select(comment => comment.CellReference + "|" + comment.Author + "|" + comment.Text));
    }

    [Fact]
    public void Adding_comments_to_a_loaded_xlsb_sheet_without_comments_follows_the_loss_policy() {
        byte[] source = SaveAsXlsb(CreateXlsx(document => document.AddSheet("Data").Cell(1, 1).Value(1)));

        using ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(source));
        loaded["Data"].AddComment("A1", "New", "Alice");

        OfficeConversionException error = Assert.Throws<OfficeConversionException>(() => loaded.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb }));
        Assert.Contains("had no comments", Assert.Single(error.Report.Diagnostics, finding => finding.Code == "xlsb-write-comment").Message);

        using var written = new MemoryStream();
        OfficeConversionReport report = loaded.Save(written, new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb, LossPolicy = OfficeLossPolicy.Report });
        Assert.Single(report.Diagnostics, finding => finding.Code == "xlsb-write-comment" && finding.Location == "sheet:Data");
        using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(written.ToArray()));
        Assert.Empty(reloaded["Data"].GetComments());
        Assert.Equal(1d, reloaded["Data"].Cell(1, 1).GetValue<double>());
    }

    [Theory]
    [InlineData(false, OfficeLossPolicy.Fail)]
    [InlineData(false, OfficeLossPolicy.Report)]
    [InlineData(true, OfficeLossPolicy.Fail)]
    [InlineData(true, OfficeLossPolicy.Report)]
    public void An_omitted_edit_to_a_loaded_xlsb_file_stays_pending_after_a_report_save(bool toPath, OfficeLossPolicy secondPolicy) {
        byte[] source = SaveAsXlsb(CreateXlsx(document => document.AddSheet("Data").Cell(1, 1).Value(1)));
        string directory = Path.Combine(Path.GetTempPath(), "OfficeIMO-xlsb-pending-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            using ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(source));
            loaded["Data"].AddComment("A1", "New", "Alice");

            OfficeConversionReport first = Save(loaded, toPath, Path.Combine(directory, "first.xlsb"), OfficeLossPolicy.Report, out _);
            Assert.Contains(first.Diagnostics, finding => finding.Code == "xlsb-write-comment");

            string secondPath = Path.Combine(directory, "second.xlsb");
            if (secondPolicy == OfficeLossPolicy.Fail) {
                OfficeConversionException refusal = Assert.Throws<OfficeConversionException>(() => Save(loaded, toPath, secondPath, secondPolicy, out _));
                Assert.Contains(refusal.Report.Diagnostics, finding => finding.Code == "xlsb-write-comment");
            } else {
                OfficeConversionReport second = Save(loaded, toPath, secondPath, secondPolicy, out byte[] written);
                Assert.Contains(second.Diagnostics, finding => finding.Code == "xlsb-write-comment");
                using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(written));
                Assert.Equal(1d, reloaded["Data"].Cell(1, 1).GetValue<double>());
            }
            Assert.Single(loaded["Data"].GetComments());
        } finally {
            Directory.Delete(directory, recursive: true);
        }

        static OfficeConversionReport Save(ExcelDocument document, bool toPath, string path, OfficeLossPolicy policy, out byte[] written) {
            var options = new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb, LossPolicy = policy };
            if (toPath) {
                OfficeConversionReport report = document.Save(path, options);
                written = File.ReadAllBytes(path);
                return report;
            }
            using var stream = new MemoryStream();
            OfficeConversionReport streamed = document.Save(stream, options);
            written = stream.ToArray();
            return streamed;
        }
    }

    [Fact]
    public void A_rich_note_keeps_its_fonts_when_the_stylesheet_is_left_out() {
        using ExcelDocument created = ExcelDocument.Create();
        ExcelSheet sheet = created.AddSheet("Data");
        sheet.Cell(1, 1).Value("Styled");
        sheet.AddComment(1, 1, new[] {
            new ExcelRichTextRun("Bold") { Bold = true, FontFamily = "Courier New" },
            new ExcelRichTextRun(" plain")
        });
        using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(created, package =>
            package.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.Borders!.Append(new DocumentFormat.OpenXml.Spreadsheet.Border(
                new DocumentFormat.OpenXml.Spreadsheet.VerticalBorder { Style = DocumentFormat.OpenXml.Spreadsheet.BorderStyleValues.Thin })));

        using var written = new MemoryStream();
        OfficeConversionReport report = document.Save(written, new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb, LossPolicy = OfficeLossPolicy.Report });

        Assert.Contains(report.Diagnostics, finding => finding.Code == "xlsb-write-style");
        using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(written.ToArray()));
        ExcelCommentInfo note = Assert.Single(reloaded["Data"].GetComments());
        Assert.Equal("Bold plain", note.Text);
        ExcelRichTextRun bold = Assert.Single(note.RichTextRuns, run => run.Text == "Bold");
        Assert.True(bold.Bold);
        Assert.Equal("Courier New", bold.FontFamily);
    }

    [Fact]
    public void Native_write_refuses_processing_instruction_in_the_note_list() {
        using ExcelDocument created = ExcelDocument.Create();
        created.AddSheet("Data").AddComment("A1", "Note", "Alice");
        using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(created, package =>
            SingleCommentList(package).Append(
                new DocumentFormat.OpenXml.OpenXmlMiscNode(System.Xml.XmlNodeType.ProcessingInstruction, "<?vendor preserve?>")));

        var error = Assert.Throws<OfficeConversionException>(() => document.ToBytes(ExcelFileFormat.Xlsb));
        Assert.Contains("legacy comment content", error.Message);
    }

    [Fact]
    public void Threaded_comments_are_refused_by_native_xlsb_generation() {
        byte[] xlsx = CreateXlsx(document => document.AddSheet("Data").AddThreadedComment("A1", "Discuss", "Alice"));

        using ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(xlsx));
        OfficeConversionException error = Assert.Throws<OfficeConversionException>(() => loaded.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb }));
        Assert.Contains("threaded comments", error.Message);
    }

    private static byte[] SetFirstNativeNoteIdentity(byte[] package, Guid guid) {
        using var revised = new MemoryStream();
        revised.Write(package, 0, package.Length);
        using (var archive = new ZipArchive(revised, ZipArchiveMode.Update, leaveOpen: true)) {
            var entry = archive.GetEntry(CommentsPart)!;
            IReadOnlyList<XlsbRecord> records;
            using (Stream contents = entry.Open()) records = XlsbRecordReader.ReadAll(contents);
            var first = records.First(record => record.Type == Reader.BrtBeginComment);
            Buffer.BlockCopy(guid.ToByteArray(), 0, first.Data, 20, 16);
            entry.Delete();
            using Stream output = archive.CreateEntry(CommentsPart).Open();
            foreach (XlsbRecord record in records) XlsbRecordWriter.Write(output, record.Type, record.Data);
        }
        return revised.ToArray();
    }

    private static DocumentFormat.OpenXml.Spreadsheet.CommentList SingleCommentList(DocumentFormat.OpenXml.Packaging.SpreadsheetDocument package) =>
        package.WorkbookPart!.WorksheetParts.Single().WorksheetCommentsPart!.Comments!.CommentList!;

    private static byte[] CreateXlsx(Action<ExcelDocument> build) {
        using ExcelDocument document = ExcelDocument.Create();
        build(document);
        return document.ToBytes();
    }

    private static byte[] SaveAsXlsb(byte[] xlsx) {
        using ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(xlsx));
        return loaded.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
    }
}
