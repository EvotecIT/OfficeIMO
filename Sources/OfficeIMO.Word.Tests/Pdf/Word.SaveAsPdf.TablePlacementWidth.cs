using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word.Pdf;
using OfficeIMO.Word;
using System.Reflection;
using System.Text;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void TableLayoutCache_AccountsForNestedTablesInsideCellContentControls() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeNestedTableContentControlWidth.docx");
        using WordDocument document = WordDocument.Create(docPath);
        WordTable outer = document.AddTable(1, 1);
        WordTableCell cell = outer.Rows[0].Cells[0];
        WordTable nested = cell.AddTable(1, 2);
        foreach (WordTableCell nestedCell in nested.Rows[0].Cells) {
            nestedCell.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(2880) * 635)));
        }

        cell.Edit(c => {
            Table nestedTable = c.Elements<Table>().Single();
            nestedTable.Remove();
            c.Append(new SdtBlock(
                new SdtProperties(new SdtAlias { Val = "Nested table host" }),
                new SdtContentBlock(nestedTable)));
        });

        OfficeIMO.Word.Pdf.TableLayout layout = TableLayoutCache.GetLayout(outer);

        Assert.Single(cell.DirectNestedTables);
        Assert.True(Assert.Single(layout.ColumnWidths) >= 288F);
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Renders_Table_Placement() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeTablePlacement.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeTablePlacement.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            WordTable leftTable = document.AddTable(1, 2);
            ConfigurePlacementTable(leftTable, "LeftTbl", OfficeHorizontalAlignment.Left);

            document.AddParagraph("between left and center");

            WordTable centerTable = document.AddTable(1, 2);
            ConfigurePlacementTable(centerTable, "CenterTbl", OfficeHorizontalAlignment.Center);

            document.AddParagraph("between center and right");

            WordTable rightTable = document.AddTable(1, 2);
            ConfigurePlacementTable(rightTable, "RightTbl", OfficeHorizontalAlignment.Right);

            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(400),OfficeIMO.OfficeLength.Points(500)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(40))
            });
        }

        byte[] bytes = File.ReadAllBytes(pdfPath);
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        var words = pdf.GetPage(1).GetWords().ToList();
        var left = Assert.Single(words, word => word.Text == "LeftTbl");
        var center = Assert.Single(words, word => word.Text == "CenterTbl");
        var right = Assert.Single(words, word => word.Text == "RightTbl");

        Assert.True(center.BoundingBox.Left > left.BoundingBox.Left + 70D);
        Assert.True(right.BoundingBox.Left > center.BoundingBox.Left + 70D);
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Renders_Table_Style_Alignment() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeTableStyleAlignment.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeTableStyleAlignment.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            WordPartXml.EditStyles(document, styles => styles.Append(new Style(
                new StyleName { Val = "Generic Centered Table" },
                new StyleTableProperties(new TableJustification {
                    Val = TableRowAlignmentValues.Center
                }))
            { Type = StyleValues.Table, StyleId = "GenericCenteredTable" }));

            WordTable leftTable = document.AddTable(1, 2);
            ConfigurePlacementTable(leftTable, "StyleLeft", OfficeHorizontalAlignment.Left);

            document.AddParagraph("between styled alignment tables");

            WordTable styledTable = document.AddTable(1, 2);
            foreach (WordTableCell cell in styledTable.Rows[0].Cells) {
                cell.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(1440) * 635)));
            }

            styledTable.Rows[0].Cells[0].Paragraphs[0].Text = "StyleCenter";
            styledTable.Rows[0].Cells[1].Paragraphs[0].Text = "Value";
            styledTable.Edit(t => t.GetFirstChild<TableProperties>()!.TableStyle = new TableStyle { Val = "GenericCenteredTable" });

            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(400),OfficeIMO.OfficeLength.Points(360)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(40))
            });
        }

        byte[] bytes = File.ReadAllBytes(pdfPath);
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        var words = pdf.GetPage(1).GetWords().ToList();
        var left = Assert.Single(words, word => word.Text == "StyleLeft");
        var center = Assert.Single(words, word => word.Text == "StyleCenter");

        Assert.True(center.BoundingBox.Left > left.BoundingBox.Left + 70D,
            $"Expected Word table style alignment to center the native table. Left x: {left.BoundingBox.Left:0.##}; centered x: {center.BoundingBox.Left:0.##}.");
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Renders_Table_Position_Horizontal_Alignment() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeTablePositionHorizontalAlignment.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeTablePositionHorizontalAlignment.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            WordTable defaultTable = document.AddTable(1, 2);
            ConfigurePlacementTable(defaultTable, "PosLeft", OfficeHorizontalAlignment.Left);

            document.AddParagraph("between positioned alignment tables");

            WordTable positionedTable = document.AddTable(1, 2);
            ConfigurePlacementTable(positionedTable, "PosCenter", OfficeHorizontalAlignment.Left);
            positionedTable.Alignment = null;
            positionedTable.Position.HorizontalAnchor = WordTableHorizontalAnchor.Margin;
            positionedTable.Position.VerticalAnchor = WordTableVerticalAnchor.Text;
            positionedTable.Position.TablePositionXAlignment = WordHorizontalPlacement.Center;

            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(400),OfficeIMO.OfficeLength.Points(320)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(40))
            });
        }

        byte[] bytes = File.ReadAllBytes(pdfPath);
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        var words = pdf.GetPage(1).GetWords().ToList();
        var left = Assert.Single(words, word => word.Text == "PosLeft");
        var center = Assert.Single(words, word => word.Text == "PosCenter");

        Assert.True(center.BoundingBox.Left > left.BoundingBox.Left + 70D,
            $"Expected Word floating table horizontal alignment to center the native table. Left x: {left.BoundingBox.Left:0.##}; centered x: {center.BoundingBox.Left:0.##}.");
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Renders_Table_Position_X_Offset() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeTablePositionXOffset.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeTablePositionXOffset.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            WordTable defaultTable = document.AddTable(1, 1);
            ConfigureMarginTable(defaultTable, "PositionDefault");

            document.AddParagraph("between positioned offset tables");

            WordTable positionedTable = document.AddTable(1, 1);
            ConfigureMarginTable(positionedTable, "PositionOffset");
            positionedTable.Position.HorizontalAnchor = WordTableHorizontalAnchor.Margin;
            positionedTable.Position.VerticalAnchor = WordTableVerticalAnchor.Text;
            positionedTable.Position.TablePositionX = global::OfficeIMO.OfficeLength.Points(36);

            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(400),OfficeIMO.OfficeLength.Points(280)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(40))
            });
        }

        byte[] bytes = File.ReadAllBytes(pdfPath);
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        var words = pdf.GetPage(1).GetWords().ToList();
        var defaultWord = Assert.Single(words, word => word.Text == "PositionDefault");
        var positionedWord = Assert.Single(words, word => word.Text == "PositionOffset");

        Assert.True(positionedWord.BoundingBox.Left > defaultWord.BoundingBox.Left + 30D,
            $"Expected Word floating table X offset to move the native table right. Default x: {defaultWord.BoundingBox.Left:0.##}; positioned x: {positionedWord.BoundingBox.Left:0.##}.");
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Renders_Table_Preferred_Dxa_Width() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeTablePreferredWidth.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeTablePreferredWidth.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            WordTable preferred = document.AddTable(1, 2);
            preferred.LayoutMode = WordTableLayoutMode.Fixed;
            preferred.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(2160) * 635)));
            preferred.Rows[0].Cells[0].Paragraphs[0].Text = "NA";
            preferred.Rows[0].Cells[1].Paragraphs[0].Text = "NB";

            document.AddParagraph("between width tables");

            WordTable defaultWidth = document.AddTable(1, 2);
            defaultWidth.Rows[0].Cells[0].Paragraphs[0].Text = "FA";
            defaultWidth.Rows[0].Cells[1].Paragraphs[0].Text = "FB";

            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(400),OfficeIMO.OfficeLength.Points(500)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(40))
            });
        }

        byte[] bytes = File.ReadAllBytes(pdfPath);
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        var words = pdf.GetPage(1).GetWords().ToList();
        var narrowLeft = Assert.Single(words, word => word.Text == "NA");
        var narrowRight = Assert.Single(words, word => word.Text == "NB");
        var defaultLeft = Assert.Single(words, word => word.Text == "FA");
        var defaultRight = Assert.Single(words, word => word.Text == "FB");

        double preferredGap = narrowRight.BoundingBox.Left - narrowLeft.BoundingBox.Left;
        double defaultGap = defaultRight.BoundingBox.Left - defaultLeft.BoundingBox.Left;
        Assert.True(preferredGap < defaultGap - 40D, $"Expected preferred DXA table width to narrow the native table. Preferred gap: {preferredGap}; default gap: {defaultGap}.");
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Renders_Percentage_Cell_Widths_As_Column_Weights() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeTablePercentageCellWidths.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeTablePercentageCellWidths.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            WordTable table = document.AddTable(1, 2);
            table.LayoutMode = WordTableLayoutMode.Fixed;
            table.Width = WordTableWidth.Percent((5000) / 50d);
            table.Rows[0].Cells[0].Width = WordTableWidth.Percent((1000) / 50d);
            table.Rows[0].Cells[1].Width = WordTableWidth.Percent((4000) / 50d);
            table.Rows[0].Cells[0].Paragraphs[0].Text = "PctLeft";
            table.Rows[0].Cells[1].Paragraphs[0].Text = "PctWide";

            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(400),OfficeIMO.OfficeLength.Points(260)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(40)),
                PdfOptions = { FontFamily = "Helvetica" }
            });
        }

        byte[] bytes = File.ReadAllBytes(pdfPath);
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        var words = pdf.GetPage(1).GetWords().ToList();
        var left = Assert.Single(words, word => word.Text == "PctLeft");
        var wide = Assert.Single(words, word => word.Text == "PctWide");

        double gap = wide.BoundingBox.Left - left.BoundingBox.Left;
        Assert.InRange(gap, 55D, 115D);
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Renders_Table_Style_Left_Indent() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeTableStyleRenderedLeftIndent.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeTableStyleRenderedLeftIndent.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            WordPartXml.EditStyles(document, styles => styles.Append(new Style(
                new StyleName { Val = "Generic Rendered Indented Table" },
                new StyleTableProperties(new TableIndentation {
                    Width = 720,
                    Type = TableWidthUnitValues.Dxa
                }))
            { Type = StyleValues.Table, StyleId = "GenericRenderedIndentedTable" }));

            WordTable defaultTable = document.AddTable(1, 1);
            ConfigureMarginTable(defaultTable, "DefaultStyleIndent");

            document.AddParagraph("between style indent tables");

            WordTable styledTable = document.AddTable(1, 1);
            ConfigureMarginTable(styledTable, "StyledIndent");
            styledTable.Edit(t => t.GetFirstChild<TableProperties>()!.TableStyle = new TableStyle { Val = "GenericRenderedIndentedTable" });

            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(400),OfficeIMO.OfficeLength.Points(280)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(40))
            });
        }

        byte[] bytes = File.ReadAllBytes(pdfPath);
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        var words = pdf.GetPage(1).GetWords().ToList();
        var defaultWord = Assert.Single(words, word => word.Text == "DefaultStyleIndent");
        var styledWord = Assert.Single(words, word => word.Text == "StyledIndent");

        Assert.True(styledWord.BoundingBox.Left > defaultWord.BoundingBox.Left + 30D,
            $"Expected table style indentation to move the styled native table right. Default x: {defaultWord.BoundingBox.Left:0.##}; styled x: {styledWord.BoundingBox.Left:0.##}.");
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Automatic_Frame_Preserves_Cell_Widths_With_A_Style_Width() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeTableStyleRenderedPreferredWidth.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeTableStyleRenderedPreferredWidth.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            WordPartXml.EditStyles(document, styles => styles.Append(new Style(
                new StyleName { Val = "Generic Rendered Width Table" },
                new StyleTableProperties(new TableWidth {
                    Width = "1440",
                    Type = TableWidthUnitValues.Dxa
                }))
            { Type = StyleValues.Table, StyleId = "GenericRenderedWidthTable" }));

            WordTable defaultTable = document.AddTable(1, 2);
            ConfigureCellSpacingTable(defaultTable, "DA", "DB");

            document.AddParagraph("between styled width tables");

            WordTable styledTable = document.AddTable(1, 2);
            ConfigureCellSpacingTable(styledTable, "SA", "SB");
            styledTable.Edit(t => t.GetFirstChild<TableProperties>()!.TableStyle = new TableStyle { Val = "GenericRenderedWidthTable" });

            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(400),OfficeIMO.OfficeLength.Points(280)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(40))
            });
        }

        byte[] bytes = File.ReadAllBytes(pdfPath);
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        var words = pdf.GetPage(1).GetWords().ToList();
        var defaultLeft = Assert.Single(words, word => word.Text == "DA");
        var defaultRight = Assert.Single(words, word => word.Text == "DB");
        var styledLeft = Assert.Single(words, word => word.Text == "SA");
        var styledRight = Assert.Single(words, word => word.Text == "SB");

        double defaultGap = defaultRight.BoundingBox.Left - defaultLeft.BoundingBox.Left;
        double styledGap = styledRight.BoundingBox.Left - styledLeft.BoundingBox.Left;
        Assert.InRange(defaultGap, 71.85D, 72.15D);
        Assert.InRange(styledGap, 71.85D, 72.15D);
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Renders_Table_Style_Autofit_Layout() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeTableStyleAutofitLayout.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeTableStyleAutofitLayout.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            WordPartXml.EditStyles(document, styles => styles.Append(new Style(
                new StyleName { Val = "Generic Rendered Autofit Table" },
                new StyleTableProperties(new DocumentFormat.OpenXml.Wordprocessing.TableLayout {
                    Type = TableLayoutValues.Autofit
                }))
            { Type = StyleValues.Table, StyleId = "GenericRenderedAutofitTable" }));

            WordTable fixedTable = document.AddTable(1, 2);
            fixedTable.LayoutMode = WordTableLayoutMode.Fixed;
            fixedTable.Rows[0].Cells[0].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(2880) * 635)));
            fixedTable.Rows[0].Cells[1].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(2880) * 635)));
            fixedTable.Rows[0].Cells[0].Paragraphs[0].Text = "FA";
            fixedTable.Rows[0].Cells[1].Paragraphs[0].Text = "FixedWide";

            document.AddParagraph("between style layout tables");

            WordTable styledTable = document.AddTable(1, 2);
            styledTable.Edit(t => {
                t.GetFirstChild<TableProperties>()!.TableStyle = new TableStyle { Val = "GenericRenderedAutofitTable" };
                t.GetFirstChild<TableProperties>()!.TableLayout?.Remove();
            });
            styledTable.Rows[0].Cells[0].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(2880) * 635)));
            styledTable.Rows[0].Cells[1].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(2880) * 635)));
            styledTable.Rows[0].Cells[0].Paragraphs[0].Text = "SA";
            styledTable.Rows[0].Cells[1].Paragraphs[0].Text = "StyledWide";

            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(420),OfficeIMO.OfficeLength.Points(300)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(40))
            });
        }

        byte[] bytes = File.ReadAllBytes(pdfPath);
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        var words = pdf.GetPage(1).GetWords().ToList();
        var fixedLeft = Assert.Single(words, word => word.Text == "FA");
        var fixedRight = Assert.Single(words, word => word.Text == "FixedWide");
        var styledLeft = Assert.Single(words, word => word.Text == "SA");
        var styledRight = Assert.Single(words, word => word.Text == "StyledWide");

        double fixedGap = fixedRight.BoundingBox.Left - fixedLeft.BoundingBox.Left;
        double styledGap = styledRight.BoundingBox.Left - styledLeft.BoundingBox.Left;
        // Word preserves this authored 144pt grid even when its automatic
        // layout comes from a table style and both cells contain short text.
        Assert.InRange(fixedGap, 143.9D, 144.1D);
        Assert.InRange(styledGap, 143.9D, 144.1D);
    }
}
