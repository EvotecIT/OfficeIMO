using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.IO.Compression;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Model content that a workbook loaded from XLSX keeps when it is saved with the native XLSB writer.</summary>
public sealed class ExcelXlsbModelFidelityTests {
    [Fact]
    public void Vertical_alignment_stays_bottom_unless_the_format_sets_another() {
        byte[] xlsx = CreateXlsx(document => {
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Value("Wrapped");
            sheet.Cell(1, 1).WrapText();
            sheet.Cell(2, 1).Value("Top");
        });
        uint topFormat = 0U;
        xlsx = EditXlsx(xlsx, package => {
            Stylesheet styles = package.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
            styles.CellFormats!.Append(new CellFormat(new Alignment { Vertical = VerticalAlignmentValues.Top }) {
                FontId = 0U, FillId = 0U, BorderId = 0U, NumberFormatId = 0U, FormatId = 0U, ApplyAlignment = true
            });
            topFormat = (uint)styles.CellFormats.ChildElements.Count - 1;
        }, loaded => loaded["Data"].SetCellStyleIndex(2, 1, topFormat, save: false));

        byte[] xlsb = SaveAsXlsb(xlsx, out uint wrappedStyle, out uint topStyle);

        // MS-XLSB BrtXF alcV: 0 is top and 2 is bottom, the default when the format has no vertical value.
        byte[][] cellFormats = ReadCellFormatRecords(xlsb);
        Assert.Equal(2, (cellFormats[wrappedStyle][12] >> 3) & 0x07);
        Assert.Equal(0, (cellFormats[topStyle][12] >> 3) & 0x07);
        using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(xlsb));
        Assert.Null(reloaded["Data"].Cell(1, 1).GetStyle().VerticalAlignment);
        Assert.True(reloaded["Data"].Cell(1, 1).GetStyle().WrapText);
        Assert.Equal("top", reloaded["Data"].Cell(2, 1).GetStyle().VerticalAlignmentToken);
    }

    [Fact]
    public void Wrapped_unmerged_format_from_xlsb_saves_without_a_merge_cell_flag() {
        byte[] xlsb = SaveAsXlsb(CreateXlsx(document => {
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Value("Wrapped");
            sheet.Cell(1, 1).WrapText();
            sheet.AddComment("B1", "Note", "Alice");
        }), out _, out _);

        using ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(xlsb));
        byte[] xlsx = loaded.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsx });

        using var archive = new ZipArchive(new MemoryStream(xlsx), ZipArchiveMode.Read);
        using var reader = new StreamReader(archive.GetEntry("xl/styles.xml")!.Open());
        string styles = reader.ReadToEnd();
        Assert.Contains("wrapText=\"1\"", styles);
        Assert.DoesNotContain("mergeCell=", styles);
    }

    [Fact]
    public void Built_in_and_custom_cell_styles_survive_native_xlsb_save() {
        byte[] xlsx = CreateXlsx(document => {
            document.AddSheet("Data").Cell(1, 1).Value("Styled");
        });
        xlsx = EditXlsx(xlsx, package => {
            Stylesheet styles = package.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
            styles.CellStyleFormats!.Append(
                new CellFormat { FontId = 0U, FillId = 0U, BorderId = 0U, NumberFormatId = 0U, ApplyProtection = true, Protection = new Protection { Locked = false } },
                new CellFormat { FontId = 0U, FillId = 0U, BorderId = 0U, NumberFormatId = 10U, ApplyNumberFormat = true, ApplyFont = false });
            styles.CellStyles!.RemoveAllChildren();
            styles.CellStyles.Append(
                new CellStyle { Name = "Normal", FormatId = 0U, BuiltinId = 0U },
                new CellStyle { Name = "Good", FormatId = 1U, BuiltinId = 26U },
                new CellStyle { Name = "Report total", FormatId = 2U, Hidden = true });
        });

        byte[] xlsb = SaveAsXlsb(xlsx, out _, out _);
        using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(xlsb));

        // Unlike in a cell format, a set bit in a style format's xfGrbitAtr means the style leaves that property out.
        Assert.Equal(new[] { 0, 0, 0b10 }, ReadCellFormatRecords(xlsb, styleFormats: true).Select(record => record[14] & 0x3F));
        Stylesheet stylesheet = reloaded.SdkSnapshot().WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
        CellFormat reportTotal = stylesheet.CellStyleFormats!.Elements<CellFormat>().ElementAt(2);
        Assert.False(reportTotal.ApplyFont?.Value);
        Assert.NotEqual(false, reportTotal.ApplyNumberFormat?.Value);
        Assert.False(stylesheet.CellStyleFormats!.Elements<CellFormat>().ElementAt(1).Protection?.Locked?.Value);
        CellStyle[] cellStyles = stylesheet.CellStyles!.Elements<CellStyle>().ToArray();
        Assert.Equal(new[] { "Normal", "Good", "Report total" }, cellStyles.Select(style => style.Name?.Value));
        Assert.Equal(new uint?[] { 0U, 1U, 2U }, cellStyles.Select(style => style.FormatId?.Value));
        Assert.Equal(new uint?[] { 0U, 26U, null }, cellStyles.Select(style => style.BuiltinId?.Value));
        Assert.True(cellStyles[2].Hidden?.Value);
    }

    [Fact]
    public void Formulas_referencing_other_sheets_ranges_of_sheets_and_names_save_natively() {
        byte[] xlsx = CreateXlsx(document => {
            ExcelSheet data = document.AddSheet("Data");
            ExcelSheet other = document.AddSheet("Other");
            ExcelSheet third = document.AddSheet("Third");
            data.Cell(1, 1).Value(1);
            other.Cell(1, 1).Value(2);
            third.Cell(1, 1).Value(3);
            document.SetNamedRange("Inputs", "Other!$A$1:$A$1");
            data.Cell(2, 1).Formula("Other!A1*2");
            data.Cell(3, 1).Formula("SUM(Data:Third!A1)");
            data.Cell(4, 1).Formula("SUM(Inputs)+Third!A1");
        });

        using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(SaveAsXlsb(xlsx, out _, out _)));

        ExcelSheet sheet = reloaded["Data"];
        Assert.Equal("'Other'!A1*2", sheet.GetFormulaText(2, 1));
        Assert.Equal("SUM('Data:Third'!A1)", sheet.GetFormulaText(3, 1));
        Assert.Equal("SUM(Inputs)+'Third'!A1", sheet.GetFormulaText(4, 1));
        reloaded.Calculate();
        Assert.True(sheet.TryGetCellText(2, 1, out string doubled));
        Assert.Equal("4", doubled);
    }

    [Fact]
    public void Adding_functions_the_loaded_xlsb_did_not_use_keeps_their_formulas() {
        byte[] xlsx = CreateXlsx(document => {
            ExcelSheet data = document.AddSheet("Data");
            data.Cell(1, 1).Value(4);
            data.Cell(2, 1).Formula("SUM(A1,2)");
        });
        using ExcelDocument document = ExcelDocument.Load(new MemoryStream(SaveAsXlsb(xlsx, out _, out _)));

        document["Data"].Cell(2, 1).Formula("SUM(A1,1)");
        document["Data"].Cell(3, 1).Formula("GCD(A1,6)");
        byte[] saved = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });

        using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(saved));
        Assert.Equal("SUM(A1,1)", reloaded["Data"].GetFormulaText(2, 1));
        Assert.Equal("GCD(A1,6)", reloaded["Data"].GetFormulaText(3, 1));
    }

    [Fact]
    public void Sheet_view_settings_and_selection_survive_native_xlsb_save() {
        byte[] xlsx = CreateXlsx(document => {
            document.AddSheet("Data").Cell(1, 1).Value(0);
        });
        xlsx = EditXlsx(xlsx, package => {
            SheetView view = package.WorkbookPart!.WorksheetParts.Single().Worksheet!.GetFirstChild<SheetViews>()!.GetFirstChild<SheetView>()!;
            view.RemoveAllChildren();
            view.ShowZeros = false;
            view.RightToLeft = true;
            view.ShowRowColHeaders = false;
            view.View = SheetViewValues.PageLayout;
            view.TopLeftCell = "B3";
            view.ZoomScale = 85U;
            view.ZoomScaleNormal = 85U;
            view.ZoomScalePageLayoutView = 120U;
            view.Append(new Selection { ActiveCell = "C4", SequenceOfReferences = new ListValue<StringValue> { InnerText = "C4:D6" } });
        });

        using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(SaveAsXlsb(xlsx, out _, out _)));

        SheetView actual = reloaded["Data"].SdkWorksheetPart().Worksheet!.GetFirstChild<SheetViews>()!.GetFirstChild<SheetView>()!;
        Assert.False(actual.ShowZeros?.Value);
        Assert.True(actual.RightToLeft?.Value);
        Assert.False(actual.ShowRowColHeaders?.Value);
        Assert.Equal(SheetViewValues.PageLayout, actual.View?.Value);
        Assert.Equal("B3", actual.TopLeftCell?.Value);
        Assert.Equal(85U, actual.ZoomScale?.Value);
        Assert.Equal(85U, actual.ZoomScaleNormal?.Value);
        Assert.Equal(120U, actual.ZoomScalePageLayoutView?.Value);
        Selection selection = Assert.Single(actual.Elements<Selection>());
        Assert.Equal("C4", selection.ActiveCell?.Value);
        Assert.Equal("C4:D6", selection.SequenceOfReferences?.InnerText);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Rich_cell_text_runs_survive_native_xlsb_save(bool sharedString) {
        byte[] xlsx = CreateXlsx(document => {
            ExcelSheet sheet = document.AddSheet("Data");
            var runs = new[] {
                new ExcelRichTextRun("Bold red") { Bold = true, Color = OfficeColor.Parse("#C00000") },
                new ExcelRichTextRun(" then "),
                new ExcelRichTextRun("italic") { Italic = true, FontFamily = "Arial", FontSize = OfficeLength.Points(14) }
            };
            sheet.Cell(1, 1).RichText(runs);
        });
        if (sharedString) xlsx = MoveInlineTextToSharedStrings(xlsx);

        using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(SaveAsXlsb(xlsx, out _, out _)));

        IReadOnlyList<ExcelRichTextRun> actual = reloaded["Data"].Cell(1, 1).GetRichText();
        Assert.Equal(new[] { "Bold red", " then ", "italic" }, actual.Select(run => run.Text));
        Assert.True(actual[0].Bold);
        Assert.Equal(OfficeColor.Parse("#C00000"), actual[0].Color);
        Assert.False(actual[1].Bold || actual[1].Italic);
        Assert.True(actual[2].Italic);
        Assert.Equal("Arial", actual[2].FontFamily);
        Assert.Equal(OfficeLength.Points(14), actual[2].FontSize);
    }

    [Fact]
    public void Explicit_rich_text_survives_when_its_font_matches_the_cell_font() {
        byte[] xlsx = CreateXlsx(document => {
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).RichText(new ExcelRichTextRun("Bold run") { Bold = true });
            sheet.Cell(1, 1).Bold();
            sheet.Cell(2, 1).Value("Plain text").Bold();
        });

        using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(SaveAsXlsb(xlsx, out _, out _)));

        ExcelSheet restored = reopened["Data"];
        ExcelRichTextRun run = Assert.Single(restored.Cell(1, 1).GetRichText());
        Assert.Equal("Bold run", run.Text);
        Assert.True(run.Bold);
        Assert.Empty(restored.Cell(2, 1).GetRichText());
    }

    [Fact]
    public void Rich_text_runs_without_a_typeface_or_size_keep_the_cell_font() {
        byte[] xlsx = CreateXlsx(document => {
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).RichText(new ExcelRichTextRun("Bold") { Bold = true }, new ExcelRichTextRun(" plain"));
            sheet.Cell(1, 1).FontFamily("Arial");
            sheet.Cell(1, 1).FontSize(OfficeLength.Points(20));
        });

        using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(SaveAsXlsb(xlsx, out _, out _)));

        ExcelRichTextRun bold = reloaded["Data"].Cell(1, 1).GetRichText()[0];
        Assert.True(bold.Bold);
        Assert.Equal("Arial", bold.FontFamily);
        Assert.Equal(OfficeLength.Points(20), bold.FontSize);
    }

    [Fact]
    public void Reading_native_rich_text_allows_an_unrelated_edit_to_be_saved() {
        byte[] xlsx = CreateXlsx(document => {
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).RichText(new ExcelRichTextRun("Bold") { Bold = true }, new ExcelRichTextRun(" plain"));
            sheet.Cell(2, 1).Value(1);
        });
        using ExcelDocument document = ExcelDocument.Load(new MemoryStream(SaveAsXlsb(xlsx, out _, out _)));
        ExcelSheet sheet = document["Data"];
        Assert.True(sheet.Cell(1, 1).GetRichText()[0].Bold);
        sheet.Cell(2, 1).Value(2);

        using var saved = new MemoryStream(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb }));
        using ExcelDocument reopened = ExcelDocument.Load(saved);
        ExcelSheet restored = reopened["Data"];
        Assert.Equal(2, restored.Cell(2, 1).GetValue<int>());
        var runs = restored.Cell(1, 1).GetRichText();
        Assert.Equal(new[] { "Bold", " plain" }, runs.Select(run => run.Text));
        Assert.True(runs[0].Bold);
        Assert.False(runs[1].Bold);
    }

    [Fact]
    public void Equivalent_rich_text_run_fonts_share_one_native_font() {
        byte[] xlsx = CreateXlsx(document => {
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).RichText(new ExcelRichTextRun("One") { Bold = true });
            sheet.Cell(2, 1).RichText(new ExcelRichTextRun("Two") { Bold = true });
            sheet.Cell(3, 1).RichText(new ExcelRichTextRun("Three") { Italic = true });
            ExcelGridCell cell = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData()).Single(item => item.Reference == "A2");
            OfficeXmlNode second = cell.InlineString.Descendants(OfficeXmlNamespaces.SpreadsheetML, "b").Single();
            second.DeclareNamespace("alias", second.NamespaceUri);
        });

        byte[] xlsb = SaveAsXlsb(xlsx, out _, out _);
        using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(xlsb));
        Assert.True(Assert.Single(reopened["Data"].Cell(1, 1).GetRichText()).Bold);
        Assert.True(Assert.Single(reopened["Data"].Cell(2, 1).GetRichText()).Bold);
        Assert.True(Assert.Single(reopened["Data"].Cell(3, 1).GetRichText()).Italic);
        using var archive = new ZipArchive(new MemoryStream(xlsb), ZipArchiveMode.Read);
        using Stream styles = archive.GetEntry("xl/styles.bin")!.Open();
        Assert.Equal(3, XlsbRecordReader.ReadAll(styles).Count(record => record.Type == 43)); // BrtFont
    }

    [Theory]
    [InlineData(9000)]
    [InlineData(0)]
    public void Editing_a_native_comment_retains_existing_font_heights(int heightTwips) {
        const string stylesPart = "xl/styles.bin";
        byte[] xlsx = CreateXlsx(document => document.AddSheet("Data").AddComment("A1", "Original", "Alice"));
        byte[] xlsb = RewriteBinaryPart(SaveAsXlsb(xlsx, out _, out _), stylesPart, (records, output) => {
            byte[] font = records.First(record => record.Type == 43).Data; // BrtFont
            font[0] = (byte)(heightTwips & 0xff);
            font[1] = (byte)(heightTwips >> 8);
            foreach (XlsbRecord record in records) XlsbRecordWriter.Write(output, record.Type, record.Data);
        });

        using ExcelDocument document = ExcelDocument.Load(new MemoryStream(xlsb));
        document["Data"].AddComment("A1", "Edited", "Alice");

        byte[] saved = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });

        using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(saved));
        Assert.Equal("Edited", Assert.Single(reopened["Data"].GetComments()).Text);
        Assert.Equal(ReadStyles(xlsb), ReadStyles(saved));

        static byte[] ReadStyles(byte[] workbook) {
            using var archive = new ZipArchive(new MemoryStream(workbook), ZipArchiveMode.Read);
            using Stream entry = archive.GetEntry(stylesPart)!.Open();
            using var buffer = new MemoryStream();
            entry.CopyTo(buffer);
            return buffer.ToArray();
        }
    }

    [Fact]
    public void A_namespace_declaration_does_not_rewrite_a_native_comment() {
        const string part = "xl/comments1.bin";
        byte[] xlsx = CreateXlsx(document => document.AddSheet("Data").AddComment("A1", "Keep me", "Alice"));
        byte[] xlsb = SaveAsXlsb(xlsx, out _, out _);
        Guid commentId = new Guid("f21872d6-25b0-4ad8-93fa-841485abeb32");
        xlsb = RewriteBinaryPart(xlsb, part, (records, output) => {
            foreach (XlsbRecord record in records) {
                if (record.Type == 635) commentId.ToByteArray().CopyTo(record.Data, 20); // BrtBeginComment
                XlsbRecordWriter.Write(output, record.Type, record.Data);
            }
        });

        using ExcelDocument document = ExcelDocument.Load(new MemoryStream(xlsb));
        ExcelSheet sheet = document["Data"];
        OfficeXmlNode text = Assert.Single(sheet.WorksheetPart.FirstPartOfKind(ExcelPartKind.WorksheetComments).Root
            .Descendants(OfficeXmlNamespaces.SpreadsheetML, "text"));
        text.DeclareNamespace("alias", text.NamespaceUri);
        sheet.AddComment("B1", "New note", "Alice");

        byte[] saved = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
        using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(saved));
        Assert.Equal(new[] { "Keep me", "New note" }, reopened["Data"].GetComments().Select(note => note.Text));
        using var archive = new ZipArchive(new MemoryStream(saved), ZipArchiveMode.Read);
        using Stream comments = archive.GetEntry(part)!.Open();
        XlsbRecord first = XlsbRecordReader.ReadAll(comments).First(record => record.Type == 635);
        Assert.Equal(commentId.ToByteArray(), first.Data.Skip(20).ToArray());
    }

    [Fact]
    public void A_namespace_declaration_does_not_block_saving_a_table_with_native_extensions() {
        const string part = "xl/tables/table1.bin";
        byte[] xlsx = CreateXlsx(document => {
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Value("Amount");
            sheet.Cell(2, 1).Value(1);
            sheet.AddTable("A1:A2", hasHeaderRow: true, name: "Amounts");
        });
        byte[] xlsb = RewriteBinaryPart(SaveAsXlsb(xlsx, out _, out _), part, (records, output) => {
            foreach (XlsbRecord record in records) {
                if (record.Type == 344) { // BrtEndList
                    XlsbRecordWriter.Write(output, 35, new byte[4]); // BrtFRTBegin
                    XlsbRecordWriter.Write(output, 36); // BrtFRTEnd
                }
                XlsbRecordWriter.Write(output, record.Type, record.Data);
            }
        });

        using ExcelDocument document = ExcelDocument.Load(new MemoryStream(xlsb));
        ExcelSheet sheet = document["Data"];
        OfficeXmlNode table = sheet.WorksheetPart.FirstPartOfKind(ExcelPartKind.Table).Root;
        table.DeclareNamespace("alias", table.NamespaceUri);
        sheet.Cell(2, 1).Value(2);

        byte[] saved = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
        using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(saved));
        Assert.Equal(2, reopened["Data"].Cell(2, 1).GetValue<int>());
        Assert.Equal("Amounts", Assert.Single(reopened["Data"].GetTables()).Name);
        using var archive = new ZipArchive(new MemoryStream(saved), ZipArchiveMode.Read);
        using Stream tablePart = archive.GetEntry(part)!.Open();
        Assert.Contains(XlsbRecordReader.ReadAll(tablePart), record => record.Type == 35);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void Rich_text_run_font_metadata_wins_over_the_inherited_cell_font(bool runSetsTypeface) {
        byte[] xlsx = CreateXlsx(document => {
            ExcelSheet sheet = document.AddSheet("Data");
            var run = new ExcelRichTextRun("Greek") {
                Bold = true,
                FontFamily = runSetsTypeface ? "Times New Roman" : null,
                FontFamilyClassification = 3,
                FontCharacterSet = 161
            };
            sheet.Cell(1, 1).RichText(run, new ExcelRichTextRun(" plain"));
            sheet.Cell(1, 1).FontFamily("Arial");
        });

        using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(SaveAsXlsb(xlsx, out _, out _)));

        ExcelRichTextRun actual = reloaded["Data"].Cell(1, 1).GetRichText()[0];
        Assert.Equal(runSetsTypeface ? "Times New Roman" : "Arial", actual.FontFamily);
        Assert.Equal((byte)3, actual.FontFamilyClassification);
        Assert.Equal((byte)161, actual.FontCharacterSet);
    }

    [Fact]
    public void A_shared_string_index_with_surrounding_spaces_keeps_its_runs() {
        byte[] xlsx = CreateXlsx(document => {
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).RichText(new ExcelRichTextRun("Bold") { Bold = true }, new ExcelRichTextRun(" plain"));
        });
        xlsx = MoveInlineTextToSharedStrings(xlsx, loaded => {
            ExcelGridCell cell = ExcelWorksheetScan.Cells(loaded.Sheets[0].GetOrCreateSheetData()).Single();
            cell.ValueText = " " + cell.ValueText! + " ";
        });

        using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(SaveAsXlsb(xlsx, out _, out _)));

        IReadOnlyList<ExcelRichTextRun> runs = reloaded["Data"].Cell(1, 1).GetRichText();
        Assert.Equal(new[] { "Bold", " plain" }, runs.Select(run => run.Text));
        Assert.True(runs[0].Bold);
    }

    [Fact]
    public void A_text_literal_that_looks_like_an_external_reference_does_not_block_native_save() {
        byte[] xlsx = CreateXlsx(document => {
            ExcelSheet sheet = document.AddSheet("Data");
            document.AddSheet("Other").Cell(1, 1).Value(2);
            sheet.Cell(1, 1).Formula("\"'[Book.xlsx]Sheet1'!A1\"&Other!A1");
        });

        using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(SaveAsXlsb(xlsx, out _, out _)));

        Assert.Equal("\"'[Book.xlsx]Sheet1'!A1\"&'Other'!A1", reloaded["Data"].GetFormulaText(1, 1));
    }

    [Fact]
    public void A_cell_style_with_extensions_is_refused() {
        byte[] xlsx = CreateXlsx(document => {
            document.AddSheet("Data").Cell(1, 1).Value(1);
        });
        xlsx = EditXlsx(xlsx, package => {
            CellStyle normal = package.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.CellStyles!.Elements<CellStyle>().First();
            normal.Append(new ExtensionList(new Extension { Uri = "{00000000-0000-0000-0000-000000000001}" }));
        });

        using ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(xlsx));
        OfficeConversionException refused = Assert.Throws<OfficeConversionException>(() =>
            loaded.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb }));
        Assert.Contains("extensions on cell style", refused.Message);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Run_edits_with_unchanged_text_in_a_loaded_xlsb_are_written(bool sourceHasRuns) {
        byte[] xlsx = CreateXlsx(document => {
            ExcelSheet sheet = document.AddSheet("Data");
            if (sourceHasRuns) sheet.Cell(1, 1).RichText(new ExcelRichTextRun("Bold") { Bold = true }, new ExcelRichTextRun(" plain"));
            else sheet.Cell(1, 1).Value("Bold plain");
            sheet.Cell(2, 1).RichText(new ExcelRichTextRun("Kept") { Italic = true }, new ExcelRichTextRun(" runs"));
        });
        byte[] xlsb = SaveAsXlsb(xlsx, out _, out _);

        using (ExcelDocument unchanged = ExcelDocument.Load(new MemoryStream(xlsb))) {
            unchanged["Data"].Cell(3, 1).Value("edit elsewhere");
            using ExcelDocument resaved = ExcelDocument.Load(new MemoryStream(unchanged.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb })));
            Assert.True(resaved["Data"].Cell(2, 1).GetRichText()[0].Italic);
        }

        using ExcelDocument edited = ExcelDocument.Load(new MemoryStream(xlsb));
        edited["Data"].Cell(1, 1).RichText(new ExcelRichTextRun("Bold") { Italic = true }, new ExcelRichTextRun(" plain"));
        using ExcelDocument saved = ExcelDocument.Load(new MemoryStream(edited.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb })));
        IReadOnlyList<ExcelRichTextRun> runs = saved["Data"].Cell(1, 1).GetRichText();
        Assert.Equal(new[] { ("Bold", false, true), (" plain", false, false) }, runs.Select(run => (run.Text, run.Bold, run.Italic)));
        Assert.True(saved["Data"].Cell(2, 1).GetRichText()[0].Italic);
    }

    [Fact]
    public void Projected_rich_text_runs_count_against_the_cell_limit() {
        byte[] xlsx = CreateXlsx(document => {
            ExcelSheet sheet = document.AddSheet("Data");
            for (int row = 1; row <= 4; row++) {
                sheet.Cell(row, 1).RichText(new ExcelRichTextRun("A") { Bold = true }, new ExcelRichTextRun("B"), new ExcelRichTextRun("C") { Italic = true });
            }
        });
        byte[] xlsb = SaveAsXlsb(xlsx, out _, out _);

        using (ExcelDocument.Load(new MemoryStream(xlsb), new ExcelLoadOptions { MaxCells = 16 })) { }
        OfficeLimitExceededException rejected = Assert.Throws<OfficeLimitExceededException>(() =>
            ExcelDocument.Load(new MemoryStream(xlsb), new ExcelLoadOptions { MaxCells = 15 }));
        Assert.Equal("MaxCells", rejected.LimitName);
        Assert.Contains("text runs", rejected.Message);
    }

    private static byte[] CreateXlsx(Action<ExcelDocument> build) {
        using ExcelDocument document = ExcelDocument.Create();
        build(document);
        return document.ToBytes();
    }

    private static byte[] SaveAsXlsb(byte[] xlsx, out uint firstStyle, out uint secondStyle) {
        using ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(xlsx));
        ExcelGridCell[] cells = ExcelWorksheetScan.Cells(loaded.Sheets[0].GetOrCreateSheetData()).ToArray();
        firstStyle = cells.ElementAtOrDefault(0)?.StyleIndex ?? 0U;
        secondStyle = cells.ElementAtOrDefault(1)?.StyleIndex ?? 0U;
        return loaded.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
    }

    private static byte[][] ReadCellFormatRecords(byte[] xlsb, bool styleFormats = false) {
        using var archive = new ZipArchive(new MemoryStream(xlsb), ZipArchiveMode.Read);
        using var styles = new MemoryStream();
        using (Stream entry = archive.GetEntry("xl/styles.bin")!.Open()) entry.CopyTo(styles);
        styles.Position = 0;
        var records = XlsbRecordReader.ReadAll(styles);
        int collection = styleFormats ? 626 : 617; // BrtBeginCellStyleXFs or BrtBeginCellXFs
        int begin = records.ToList().FindIndex(record => record.Type == collection);
        return records.Skip(begin + 1).TakeWhile(record => record.Type == 47).Select(record => record.Data).ToArray();
    }

    private static byte[] RewriteBinaryPart(byte[] xlsb, string name, Action<IReadOnlyList<XlsbRecord>, Stream> rewrite) {
        using var package = new MemoryStream();
        package.Write(xlsb, 0, xlsb.Length);
        using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
            ZipArchiveEntry entry = archive.GetEntry(name)!;
            IReadOnlyList<XlsbRecord> records;
            using (Stream input = entry.Open()) records = XlsbRecordReader.ReadAll(input);
            entry.Delete();
            using Stream output = archive.CreateEntry(name).Open();
            rewrite(records, output);
        }
        return package.ToArray();
    }

    /// <summary>Edits a saved workbook with the SDK, loads the result, optionally continues on it, and saves it again.</summary>
    private static byte[] EditXlsx(byte[] xlsx, Action<SpreadsheetDocument> edit, Action<ExcelDocument>? then = null) {
        using ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(SdkPackageSnapshot.Edit(xlsx, edit)));
        then?.Invoke(loaded);
        return loaded.ToBytes();
    }

    /// <summary>Moves the single inline-string cell of the first worksheet into the shared string table.</summary>
    private static byte[] MoveInlineTextToSharedStrings(byte[] xlsx, Action<ExcelDocument>? then = null) =>
        EditXlsx(xlsx, package => {
            WorkbookPart workbook = package.WorkbookPart!;
            Cell cell = workbook.WorksheetParts.First().Worksheet!.Descendants<Cell>().Single(item => item.InlineString != null);
            SharedStringTablePart part = workbook.SharedStringTablePart ?? workbook.AddNewPart<SharedStringTablePart>();
            part.SharedStringTable ??= new SharedStringTable();
            part.SharedStringTable.Append(new SharedStringItem(cell.InlineString!.ChildElements.Select(item => item.CloneNode(true))));
            int index = part.SharedStringTable.Elements<SharedStringItem>().Count() - 1;
            cell.InlineString = null;
            cell.DataType = CellValues.SharedString;
            cell.CellValue = new CellValue(index.ToString(System.Globalization.CultureInfo.InvariantCulture));
        }, then);
}
