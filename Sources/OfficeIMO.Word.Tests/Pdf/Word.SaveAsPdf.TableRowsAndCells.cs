using OfficeIMO.Word.OpenXml;
using OfficeIMO.OpenXml.Internal;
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
    public void SaveAsPdf_OfficeIMOEngine_Renders_Table_Row_Height() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeTableRowHeight.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeTableRowHeight.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
            table.Rows[0].Height = global::OfficeIMO.OfficeLength.Points(80D);
            table.Rows[0].Cells[0].Paragraphs[0].Text = "TallRow";
            document.AddParagraph("AfterTall");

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
        var tableWord = Assert.Single(words, word => word.Text == "TallRow");
        var followingWord = Assert.Single(words, word => word.Text == "AfterTall");

        Assert.True(tableWord.BoundingBox.Bottom > followingWord.BoundingBox.Top + 45D);
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Omits_Hidden_Table_Cell_Text_Runs() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeHiddenTableCellText.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeHiddenTableCellText.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            WordTable table = document.AddTable(1, 2, WordTableStyle.TableGrid);
            table.LayoutMode = WordTableLayoutMode.Fixed;
            table.Rows[0].Cells[0].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(2400) * 635)));
            table.Rows[0].Cells[1].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(2400) * 635)));

            WordParagraph mixed = table.Rows[0].Cells[0].Paragraphs[0];
            mixed.Text = string.Empty;
            mixed.AddText("CellVisibleStart");
            WordParagraph hiddenRun = mixed.AddText("HiddenCellRun");
            hiddenRun.EditRun(run => (run.RunProperties ??= new RunProperties()).Vanish = new Vanish());
            mixed.AddText("CellVisibleEnd");

            WordParagraph hiddenOnly = table.Rows[0].Cells[1].Paragraphs[0];
            hiddenOnly.Text = "HiddenOnlyCell";
            hiddenOnly.EditRun(run => (run.RunProperties ??= new RunProperties()).Vanish = new Vanish());

            document.AddParagraph("AfterHiddenCellText");
            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false
            });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        string text = string.Concat(pdf.GetPages().Select(page => page.Text));
        Assert.Contains("CellVisibleStart", text);
        Assert.Contains("CellVisibleEnd", text);
        Assert.Contains("AfterHiddenCellText", text);
        Assert.DoesNotContain("HiddenCellRun", text);
        Assert.DoesNotContain("HiddenOnlyCell", text);
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Renders_Caps_Table_Cell_Text_Runs() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeCapsTableCellText.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeCapsTableCellText.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            const string styleId = "NativeCapsTableStyle";
            WordPartXml.EditStyles(document, styles => styles.Append(new Style(
                new StyleName { Val = "Native Caps Table Style" },
                new StyleRunProperties(new Caps()))
            {
                Type = StyleValues.Table,
                StyleId = styleId,
                CustomStyle = true
            }));

            WordTable table = document.AddTable(1, 2, WordTableStyle.TableGrid);
            table.LayoutMode = WordTableLayoutMode.Fixed;
            table.Edit(t => t.GetFirstChild<TableProperties>()!.TableStyle = new TableStyle { Val = styleId });
            table.Rows[0].Cells[0].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(2400) * 635)));
            table.Rows[0].Cells[1].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(2400) * 635)));

            WordParagraph direct = table.Rows[0].Cells[0].Paragraphs[0];
            direct.Text = string.Empty;
            direct.AddText("cellBeforeCaps ");
            WordParagraph capsRun = direct.AddText("capsCellRun");
            capsRun.EditRun(run => (run.RunProperties ??= new RunProperties()).Caps = new Caps());

            table.Rows[0].Cells[1].Paragraphs[0].Text = "capsTableStyle";
            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false
            });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        string text = string.Concat(pdf.GetPages().Select(page => page.Text));
        Assert.Contains("CELLBEFORECAPS", text);
        Assert.Contains("CAPSCELLRUN", text);
        Assert.Contains("CAPSTABLESTYLE", text);
        Assert.DoesNotContain("cellBeforeCaps", text);
        Assert.DoesNotContain("capsCellRun", text);
        Assert.DoesNotContain("capsTableStyle", text);
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Maps_Table_Style_Baseline_Run_Properties() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeTableStyleBaselineRun.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeTableStyleBaselineRun.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            const string styleId = "NativeBaselineTableStyle";
            WordPartXml.EditStyles(document, styles => styles.Append(new Style(
                new StyleName { Val = "Native Baseline Table Style" },
                new StyleRunProperties(
                    new FontSize { Val = "40" },
                    new VerticalTextAlignment { Val = VerticalPositionValues.Subscript }))
            {
                Type = StyleValues.Table,
                StyleId = styleId,
                CustomStyle = true
            }));

            WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
            table.LayoutMode = WordTableLayoutMode.Fixed;
            table.Edit(t => t.GetFirstChild<TableProperties>()!.TableStyle = new TableStyle { Val = styleId });
            table.Rows[0].Cells[0].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(3600) * 635)));
            table.Rows[0].Cells[0].Paragraphs[0].Text = "TableStyledSub";

            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(360),OfficeIMO.OfficeLength.Points(220)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(40)),
                PdfOptions = { FontFamily = "Helvetica" }
            });
        }

        byte[] bytes = File.ReadAllBytes(pdfPath);
        string content = ReadPdfPageContent(bytes);
        using (PdfPigDocument pdf = PdfPigDocument.Open(bytes)) {
            string pageText = string.Concat(pdf.GetPages().Select(page => page.Text));

            Assert.Equal(1, CountOccurrences(pageText, "TableStyledSub"));
        }

        Assert.Matches(@"-(?:0\.\d*[1-9]|[1-9][\d.]*)\s+Ts", content);
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Renders_Table_NonUniform_Row_Heights() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeTableNonUniformRowHeights.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeTableNonUniformRowHeights.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            WordTable table = document.AddTable(3, 1, WordTableStyle.TableGrid);
            table.Rows[0].Height = global::OfficeIMO.OfficeLength.Points(20D);
            table.Rows[0].Cells[0].Paragraphs[0].Text = "ShortA";
            table.Rows[1].Height = global::OfficeIMO.OfficeLength.Points(60D);
            table.Rows[1].Cells[0].Paragraphs[0].Text = "TallB";
            table.Rows[2].Height = global::OfficeIMO.OfficeLength.Points(20D);
            table.Rows[2].Cells[0].Paragraphs[0].Text = "ShortC";

            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(320),OfficeIMO.OfficeLength.Points(260)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(30))
            });
        }

        byte[] bytes = File.ReadAllBytes(pdfPath);
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        var words = pdf.GetPage(1).GetWords().ToList();
        var shortA = Assert.Single(words, word => word.Text == "ShortA");
        var tallB = Assert.Single(words, word => word.Text == "TallB");
        var shortC = Assert.Single(words, word => word.Text == "ShortC");

        double firstGap = shortA.BoundingBox.Bottom - tallB.BoundingBox.Bottom;
        double secondGap = tallB.BoundingBox.Bottom - shortC.BoundingBox.Bottom;
        Assert.True(secondGap > firstGap + 35D, $"Expected non-uniform Word row height to push the third row down. ShortA/TallB gap: {firstGap}; TallB/ShortC gap: {secondGap}.");
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Measures_Table_Blocks_Inside_KeepWithNext_Chains() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeParagraphTableKeepWithNextChain.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeParagraphTableKeepWithNextChain.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            const string styleId = "ParagraphTableChainKeepWithNext";
            WordPartXml.EditStyles(document, styles => styles.Append(new Style(
                new StyleName { Val = "Paragraph Table Chain Keep With Next" },
                new BasedOn { Val = "Normal" },
                new StyleParagraphProperties(new KeepNext()))
            {
                Type = StyleValues.Paragraph,
                StyleId = styleId,
                CustomStyle = true
            }));

            WordParagraph intro = document.AddParagraph("ParagraphTableChainIntro");
            intro.SpacingAfter = global::OfficeIMO.OfficeLength.Points(100D);
            document.AddParagraph("ParagraphTableChainLead").StyleId(styleId);
            WordTable table = document.AddTable(3, 1, WordTableStyle.TableGrid);
            table.Edit(t => t.GetFirstChild<TableProperties>()!.TableStyle?.Remove());
            table.Rows[0].Cells[0].Paragraphs[0].Text = "ParagraphTableChainFirst";
            table.Rows[1].Cells[0].Paragraphs[0].Text = "ParagraphTableChainSecond";
            table.Rows[2].Cells[0].Paragraphs[0].Text = "ParagraphTableChainThird";
            document.AddParagraph("ParagraphTableChainTarget");

            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(260),OfficeIMO.OfficeLength.Points(260)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(30)),
                PdfOptions = new PdfCore.PdfCreateOptions {
                    DefaultTableStyle = new PdfCore.PdfTableStyle {
                        KeepWithNext = true,
                        CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(4),
                        CellPaddingRight = global::OfficeIMO.OfficeLength.Points(4),
                        CellPaddingTop = global::OfficeIMO.OfficeLength.Points(3),
                        CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(3)
                    }, FontFamily = "Helvetica" }
            });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);

        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Contains("ParagraphTableChainIntro", pdf.GetPage(1).Text);
        Assert.DoesNotContain("ParagraphTableChainLead", pdf.GetPage(1).Text);
        Assert.DoesNotContain("ParagraphTableChainFirst", pdf.GetPage(1).Text);
        Assert.DoesNotContain("ParagraphTableChainSecond", pdf.GetPage(1).Text);
        Assert.DoesNotContain("ParagraphTableChainThird", pdf.GetPage(1).Text);
        Assert.DoesNotContain("ParagraphTableChainTarget", pdf.GetPage(1).Text);
        Assert.Contains("ParagraphTableChainLead", pdf.GetPage(2).Text);
        Assert.Contains("ParagraphTableChainFirst", pdf.GetPage(2).Text);
        Assert.Contains("ParagraphTableChainSecond", pdf.GetPage(2).Text);
        Assert.Contains("ParagraphTableChainThird", pdf.GetPage(2).Text);
        Assert.Contains("ParagraphTableChainTarget", pdf.GetPage(2).Text);
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Honors_Exact_Table_Row_Height_Rule() {
        double exactGap = RenderNativeTableRowHeightRuleGap("PdfNativeExactTableRowHeight", HeightRuleValues.Exact, "ExactAfterRow");
        double atLeastGap = RenderNativeTableRowHeightRuleGap("PdfNativeAtLeastTableRowHeight", HeightRuleValues.AtLeast, "AtLeastAfterRow");

        Assert.True(atLeastGap > exactGap + 18D, $"Expected Word atLeast row height to grow with wrapped content while exact row height keeps the following row closer. Exact gap: {exactGap:0.##}; atLeast gap: {atLeastGap:0.##}.");
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Honors_Explicit_False_Table_Row_OnOff_Properties() {
        using WordDocument document = WordDocument.Create(Path.Combine(_directoryWithFiles, "PdfNativeTableRowOnOffFalse.docx"));
        WordTable table = document.AddTable(2, 1, WordTableStyle.TableGrid);
        table.Rows[0].RepeatHeaderRow = true;
        table.Rows[0].AddTableRowProperties().WChild("tblHeader").SetAttribute(WordXml.W, "val", "off");
        table.Rows[1].AllowRowBreakAcrossPages = false;
        table.Rows[1].AddTableRowProperties().WChild("cantSplit").SetAttribute(WordXml.W, "val", "off");

        Assert.False(table.Rows[0].RepeatHeaderRow);
        Assert.True(table.Rows[1].AllowRowBreakAcrossPages);

        MethodInfo method = typeof(WordPdfConverterExtensions)
            .GetMethods(BindingFlags.NonPublic | BindingFlags.Static)
            .Single(info =>
                info.Name == "CreateNativeTableStyle" &&
                info.GetParameters().Length == 4 &&
                info.GetParameters()[3].ParameterType == typeof(double?));
        PdfCore.PdfTableStyle style = Assert.IsType<PdfCore.PdfTableStyle>(method.Invoke(null, new object?[] { table, 2, new WordPdfExportOptions(), null }));

        Assert.Equal(0, style.RepeatHeaderRowCount);
        Assert.True(style.AllowRowBreakAcrossPages);
        Assert.Null(style.RowAllowBreakAcrossPages);
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Preserves_SpacingOnly_Empty_Paragraph_After_Table() {
        double compactGap = RenderNativeAfterTableSpacingGap("PdfNativeAfterTableNoSpacingParagraph", includeSpacingParagraph: false);
        double spacedGap = RenderNativeAfterTableSpacingGap("PdfNativeAfterTableSpacingParagraph", includeSpacingParagraph: true);

        Assert.True(spacedGap > compactGap + 4D, $"Expected a spacing-only empty Word paragraph after a table to move following content down. Gap without spacer: {compactGap:0.##}; gap with spacer: {spacedGap:0.##}.");
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Wraps_Fixed_Table_Cells_Regardless_Of_NoWrap() {
        double wrappedGap = RenderNativeTableCellWrapTextGap("PdfNativeTableCellWrapText", wrapText: true);
        double noWrapGap = RenderNativeTableCellWrapTextGap("PdfNativeTableCellNoWrapText", wrapText: false);
        double explicitOffGap = RenderNativeTableCellWrapTextGap("PdfNativeTableCellNoWrapOff", wrapText: true, explicitNoWrapOff: true);

        Assert.Equal(wrappedGap, noWrapGap, precision: 3);
        Assert.Equal(wrappedGap, explicitOffGap, precision: 3);
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Renders_Table_Style_AtLeast_Line_Spacing() {
        double exactGap = RenderNativeTableStyleLineSpacingGap("PdfNativeTableStyleExactRenderedLineSpacing", LineSpacingRuleValues.Exact);
        double atLeastGap = RenderNativeTableStyleLineSpacingGap("PdfNativeTableStyleAtLeastRenderedLineSpacing", LineSpacingRuleValues.AtLeast);

        Assert.True(atLeastGap > exactGap + 14D, $"Expected Word table-style atLeast line spacing to preserve natural table line advance instead of exact compressed leading. Exact gap: {exactGap:0.##}; atLeast gap: {atLeastGap:0.##}.");
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Uses_Direct_Line_Spacing_In_Table_Cell_Paragraphs() {
        double compactGap = RenderNativeTableCellDirectLineSpacingGap("PdfNativeTableCellCompactDirectLineSpacing", lineSpacingPoints: 12D);
        double tallGap = RenderNativeTableCellDirectLineSpacingGap("PdfNativeTableCellTallDirectLineSpacing", lineSpacingPoints: 30D);

        Assert.True(tallGap > compactGap + 12D,
            $"Expected direct Word table-cell paragraph line spacing to increase wrapped native PDF line pitch. Compact gap: {compactGap:0.##}; tall gap: {tallGap:0.##}.");
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Uses_Character_Style_Font_Size_For_Table_Cell_Exact_Line_Spacing() {
        double gap = RenderNativeTableCellCharacterStyleExactLineSpacingGap();

        Assert.InRange(gap, 16D, 22D);
    }

    private double RenderNativeTableRowHeightRuleGap(string fileNamePrefix, HeightRuleValues heightRule, string followingRowText) {
        string docPath = Path.Combine(_directoryWithFiles, fileNamePrefix + ".docx");
        string pdfPath = Path.Combine(_directoryWithFiles, fileNamePrefix + ".pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            WordTable table = document.AddTable(2, 1, WordTableStyle.TableGrid);
            table.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(2200) * 635)));
            if (heightRule == HeightRuleValues.AtLeast) table.Rows[0].MinimumHeight = global::OfficeIMO.OfficeLength.Points(18D);
            else table.Rows[0].Height = global::OfficeIMO.OfficeLength.Points(18D);
            table.Rows[0].Cells[0].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(2200) * 635)));
            // Keep enough wrapped lines to exceed the minimum height under font substitution too.
            table.Rows[0].Cells[0].Paragraphs[0].Text = "Alpha Beta Gamma Delta Epsilon Zeta Eta Theta Iota Kappa Lambda Mu Nu Xi Omicron Pi Rho Sigma Tau Upsilon Phi Chi Psi Omega";
            table.Rows[1].Cells[0].Paragraphs[0].Text = followingRowText;

            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(360),OfficeIMO.OfficeLength.Points(320)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(30)),
                PdfOptions = { FontFamily = "Helvetica" }
            });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        var words = pdf.GetPage(1).GetWords().ToList();
        var firstRow = Assert.Single(words, word => word.Text == "Alpha");
        var followingRow = Assert.Single(words, word => word.Text == followingRowText);
        return firstRow.BoundingBox.Bottom - followingRow.BoundingBox.Bottom;
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Expands_Percentage_Width_Table_To_Content_Frame() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativePercentageWidthTable.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativePercentageWidthTable.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            WordTable table = document.AddTable(1, 2, WordTableStyle.TableGrid);
            table.Width = WordTableWidth.Percent((5000) / 50d);
            table.Rows[0].Cells[0].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(1440) * 635)));
            table.Rows[0].Cells[1].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(1440) * 635)));
            table.Rows[0].Cells[0].Paragraphs[0].Text = "LeftColumn";
            table.Rows[0].Cells[1].Paragraphs[0].Text = "RightColumn";

            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(400),OfficeIMO.OfficeLength.Points(300)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(40))
            });
        }

        byte[] bytes = File.ReadAllBytes(pdfPath);
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        var words = pdf.GetPage(1).GetWords().ToList();
        var left = Assert.Single(words, word => word.Text == "LeftColumn");
        var right = Assert.Single(words, word => word.Text == "RightColumn");

        Assert.InRange(left.BoundingBox.Left, 42D, 55D);
        Assert.True(right.BoundingBox.Left > 195D, $"Expected a 100% Word table to expand to the content frame. RightColumn left: {right.BoundingBox.Left}.");
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Honors_Table_Row_GridBefore_Offsets() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeTableRowGridBefore.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeTableRowGridBefore.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            WordTable table = document.AddTable(2, 3, WordTableStyle.TableGrid);
            table.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(4320) * 635)));
            table.LayoutMode = WordTableLayoutMode.Fixed;
            table.GridColumnWidths = new List<int> { 1440, 1440, 1440 }.Select(value => global::OfficeIMO.OfficeLength.Emus(checked((long)value * 635))).ToList();
            foreach (WordTableRow row in table.Rows) {
                foreach (WordTableCell cell in row.Cells) {
                    cell.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(1440) * 635)));
                }
            }

            table.Rows[0].Cells[0].Paragraphs[0].Text = "GBLeft";
            table.Rows[0].Cells[1].Paragraphs[0].Text = "GBMid";
            table.Rows[0].Cells[2].Paragraphs[0].Text = "GBRight";
            table.Rows[1].Cells[0].Paragraphs[0].Text = "GBOffset";
            table.Rows[1].Cells[1].Paragraphs[0].Text = "GBEnd";
            table.Rows[1].Cells[2].Remove();
            table.Rows[1].AddTableRowProperties().Append(WordNodeXml.Node(new GridBefore { Val = 1 }));

            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(420),OfficeIMO.OfficeLength.Points(260)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(40)),
                PdfOptions = { FontFamily = "Helvetica" }
            });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        var words = pdf.GetPage(1).GetWords().ToList();
        var left = Assert.Single(words, word => word.Text == "GBLeft");
        var middle = Assert.Single(words, word => word.Text == "GBMid");
        var offset = Assert.Single(words, word => word.Text == "GBOffset");
        var end = Assert.Single(words, word => word.Text == "GBEnd");

        Assert.True(offset.BoundingBox.Left > left.BoundingBox.Left + 55D,
            $"Expected Word gridBefore to offset the second row into the middle grid column. Left x: {left.BoundingBox.Left:0.##}; offset x: {offset.BoundingBox.Left:0.##}.");
        Assert.InRange(Math.Abs(offset.BoundingBox.Left - middle.BoundingBox.Left), 0D, 8D);
        Assert.True(end.BoundingBox.Left > offset.BoundingBox.Left + 55D,
            $"Expected the second physical cell after gridBefore to land in the right grid column. Offset x: {offset.BoundingBox.Left:0.##}; end x: {end.BoundingBox.Left:0.##}.");
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Honors_Table_Row_GridAfter_Offsets() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeTableRowGridAfter.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeTableRowGridAfter.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            WordTable table = document.AddTable(1, 3, WordTableStyle.TableGrid);
            table.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(4320) * 635)));
            table.LayoutMode = WordTableLayoutMode.Fixed;
            table.GridColumnWidths = new List<int> { 1440, 1440, 1440 }.Select(value => global::OfficeIMO.OfficeLength.Emus(checked((long)value * 635))).ToList();
            foreach (WordTableCell cell in table.Rows[0].Cells) {
                cell.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(1440) * 635)));
            }

            table.Rows[0].Cells[0].Paragraphs[0].Text = "GALeft";
            table.Rows[0].Cells[1].Paragraphs[0].Text = "GAMid";
            table.Rows[0].Cells[2].Remove();
            table.Rows[0].AddTableRowProperties().Append(WordNodeXml.Node(new GridAfter { Val = 1 }));

            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(420),OfficeIMO.OfficeLength.Points(220)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(40)),
                PdfOptions = { FontFamily = "Helvetica" }
            });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        var words = pdf.GetPage(1).GetWords().ToList();
        var left = Assert.Single(words, word => word.Text == "GALeft");
        var middle = Assert.Single(words, word => word.Text == "GAMid");

        // Word drops a column that no row uses, so the two cells share the whole 216 points.
        double gap = middle.BoundingBox.Left - left.BoundingBox.Left;
        Assert.InRange(gap, 107D, 109D);
    }

    private double RenderNativeAfterTableSpacingGap(string fileNamePrefix, bool includeSpacingParagraph) {
        string tableMarker = fileNamePrefix + "Table";
        string afterMarker = fileNamePrefix + "After";
        string docPath = Path.Combine(_directoryWithFiles, fileNamePrefix + ".docx");
        string pdfPath = Path.Combine(_directoryWithFiles, fileNamePrefix + ".pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
            table.Rows[0].Cells[0].Paragraphs[0].Text = tableMarker;

            if (includeSpacingParagraph) {
                WordParagraph blank = document.AddParagraph();
                blank.SpacingAfter = global::OfficeIMO.OfficeLength.Points(6D);
            }

            WordParagraph after = document.AddParagraph(afterMarker);
            after.SpacingAfter = global::OfficeIMO.OfficeLength.Zero;

            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(360),OfficeIMO.OfficeLength.Points(260)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(36)),
                PdfOptions = { FontFamily = "Helvetica" }
            });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        var words = pdf.GetPage(1).GetWords().ToList();
        double tableY = Assert.Single(words, word => word.Text == tableMarker).BoundingBox.Bottom;
        double afterY = Assert.Single(words, word => word.Text == afterMarker).BoundingBox.Bottom;
        return tableY - afterY;
    }

    private double RenderNativeTableCellWrapTextGap(string fileNamePrefix, bool wrapText, bool explicitNoWrapOff = false) {
        const string tableMarker = "Start";
        const string afterMarker = "After";
        string docPath = Path.Combine(_directoryWithFiles, fileNamePrefix + ".docx");
        string pdfPath = Path.Combine(_directoryWithFiles, fileNamePrefix + ".pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
            table.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(900) * 635)));
            table.LayoutMode = WordTableLayoutMode.Fixed;
            WordTableCell cell = table.Rows[0].Cells[0];
            cell.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(900) * 635)));
            cell.WrapText = wrapText;
            if (explicitNoWrapOff) {
                cell.Edit(c => c.TableCellProperties!.AddChild(new NoWrap { Val = OnOffOnlyValues.Off }, true));
            }
            cell.Paragraphs[0].Text = tableMarker + " Alpha Beta Gamma Delta Epsilon";

            WordParagraph after = document.AddParagraph(afterMarker);
            after.SpacingAfter = global::OfficeIMO.OfficeLength.Zero;

            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(360),OfficeIMO.OfficeLength.Points(260)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(36)),
                PdfOptions = { FontFamily = "Helvetica" }
            });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        var words = pdf.GetPage(1).GetWords().ToList();
        double tableY = Assert.Single(words, word => word.Text == tableMarker).BoundingBox.Bottom;
        double afterY = Assert.Single(words, word => word.Text == afterMarker).BoundingBox.Bottom;
        return tableY - afterY;
    }

    private double RenderNativeTableStyleLineSpacingGap(string fileNamePrefix, LineSpacingRuleValues lineSpacingRule) {
        const string firstMarker = "TSFirst";
        const string secondMarker = "TSSecond";
        string docPath = Path.Combine(_directoryWithFiles, fileNamePrefix + ".docx");
        string pdfPath = Path.Combine(_directoryWithFiles, fileNamePrefix + ".pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            string styleId = fileNamePrefix + "Style";
            WordPartXml.EditStyles(document, styles => styles.Append(new Style(
                new StyleName { Val = fileNamePrefix + " Style" },
                new StyleRunProperties(new FontSize { Val = "48" }),
                new StyleParagraphProperties(new SpacingBetweenLines {
                    After = "0",
                    Line = "120",
                    LineRule = lineSpacingRule
                }))
            {
                Type = StyleValues.Table,
                StyleId = styleId,
                CustomStyle = true
            }));

            WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
            table.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(2880) * 635)));
            table.Edit(t => t.GetFirstChild<TableProperties>()!.TableStyle = new TableStyle { Val = styleId });
            WordParagraph paragraph = table.Rows[0].Cells[0].Paragraphs[0];
            paragraph.Text = firstMarker;
            paragraph.AddBreak();
            paragraph.AddText(secondMarker);

            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(360),OfficeIMO.OfficeLength.Points(260)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(36)),
                PdfOptions = { FontFamily = "Helvetica" }
            });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        var words = pdf.GetPage(1).GetWords().ToList();
        double firstY = Assert.Single(words, word => word.Text == firstMarker).BoundingBox.Bottom;
        double secondY = Assert.Single(words, word => word.Text == secondMarker).BoundingBox.Bottom;
        return firstY - secondY;
    }

    private double RenderNativeTableCellDirectLineSpacingGap(string fileNamePrefix, double lineSpacingPoints) {
        const string firstMarker = "Alpha";
        const string secondMarker = "Beta";
        string docPath = Path.Combine(_directoryWithFiles, fileNamePrefix + ".docx");
        string pdfPath = Path.Combine(_directoryWithFiles, fileNamePrefix + ".pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
            table.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(900) * 635)));
            table.LayoutMode = WordTableLayoutMode.Fixed;
            WordTableCell cell = table.Rows[0].Cells[0];
            cell.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(900) * 635)));

            WordParagraph paragraph = cell.Paragraphs[0];
            paragraph.Text = firstMarker + " " + secondMarker;
            paragraph.SpacingAfter = global::OfficeIMO.OfficeLength.Zero;
            paragraph.LineSpacing = global::OfficeIMO.OfficeLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(lineSpacingPoints));

            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(360),OfficeIMO.OfficeLength.Points(260)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(36)),
                PdfOptions = { FontFamily = "Helvetica" }
            });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        var words = pdf.GetPage(1).GetWords().ToList();
        double firstY = Assert.Single(words, word => word.Text == firstMarker).BoundingBox.Bottom;
        double secondY = Assert.Single(words, word => word.Text == secondMarker).BoundingBox.Bottom;
        return firstY - secondY;
    }

    private double RenderNativeTableCellCharacterStyleExactLineSpacingGap() {
        const string firstMarker = "Alpha";
        const string secondMarker = "Beta";
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeTableCellCharacterStyleExactLineSpacing.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeTableCellCharacterStyleExactLineSpacing.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            const string styleId = "NativeTableCellExactLineCharacterStyle";
            WordPartXml.EditStyles(document, styles => styles.Append(new Style(
                new StyleName { Val = "Native Table Cell Exact Line Character Style" },
                new StyleRunProperties(new FontSize { Val = "64" }))
            {
                Type = StyleValues.Character,
                StyleId = styleId,
                CustomStyle = true
            }));

            WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
            table.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(3000) * 635)));
            table.LayoutMode = WordTableLayoutMode.Fixed;
            WordTableCell cell = table.Rows[0].Cells[0];
            cell.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(3000) * 635)));

            WordParagraph paragraph = cell.Paragraphs[0];
            paragraph.Text = string.Empty;
            paragraph.AddText(firstMarker).CharacterStyleId(styleId);
            paragraph.AddBreak();
            paragraph.AddText(secondMarker).CharacterStyleId(styleId);
            paragraph.SpacingAfter = global::OfficeIMO.OfficeLength.Zero;
            paragraph.LineSpacing = global::OfficeIMO.OfficeLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(18D));

            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(360),OfficeIMO.OfficeLength.Points(260)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(36)),
                PdfOptions = { FontFamily = "Helvetica" }
            });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        var words = pdf.GetPage(1).GetWords().ToList();
        double firstY = Assert.Single(words, word => word.Text == firstMarker).BoundingBox.Bottom;
        double secondY = Assert.Single(words, word => word.Text == secondMarker).BoundingBox.Bottom;
        return firstY - secondY;
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Uses_DocDefaults_For_Unstyled_Table_Text() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeTableDocDefaults.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeTableDocDefaults.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            WordPartXml.EditStyles(document, styles => {
                RunPropertiesBaseStyle runDefaults = styles.DocDefaults!.GetFirstChild<RunPropertiesDefault>()!.GetFirstChild<RunPropertiesBaseStyle>()!;
                runDefaults.GetFirstChild<FontSize>()!.Val = "28";
                runDefaults.GetFirstChild<FontSizeComplexScript>()!.Val = "28";
            });

            WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
            table.Rows[0].Cells[0].Paragraphs[0].Text = "InheritedTableSize";

            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(360),OfficeIMO.OfficeLength.Points(220)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(40))
            });
        }

        string content = ReadPdfPageContent(File.ReadAllBytes(pdfPath));
        Assert.Matches(@"/[^\s/]+\s+14\s+Tf", content);

        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        Assert.Contains("InheritedTableSize", pdf.GetPage(1).Text);
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Uses_Table_Style_Run_Properties_For_Cell_Text() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeTableStyleRunProperties.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeTableStyleRunProperties.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            const string styleId = "NativeTableRunProperties";
            WordPartXml.EditStyles(document, styles => styles.Append(new Style(
                new StyleName { Val = "Native Table Run Properties" },
                new StyleRunProperties(
                    new Color { Val = "C00000" },
                    new FontSize { Val = "28" }))
            {
                Type = StyleValues.Table,
                StyleId = styleId,
                CustomStyle = true
            }));

            WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
            table.Edit(t => t.GetFirstChild<TableProperties>()!.TableStyle = new TableStyle { Val = styleId });
            table.Rows[0].Cells[0].Paragraphs[0].Text = "StyledTableRun";

            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(360),OfficeIMO.OfficeLength.Points(220)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(40)),
                PdfOptions = { FontFamily = "Helvetica" }
            });
        }

        string content = ReadPdfPageContent(File.ReadAllBytes(pdfPath));
        Assert.Matches(@"/[^\s/]+\s+14\s+Tf", content);
        Assert.Contains("0.753 0 0 rg", content);

        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        Assert.Contains("StyledTableRun", pdf.GetPage(1).Text);
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Uses_Table_Style_Shading_For_Cell_Fills() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeTableStyleShading.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeTableStyleShading.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            const string styleId = "NativeTableStyleShading";
            WordPartXml.EditStyles(document, styles => styles.Append(new Style(
                new StyleName { Val = "Native Table Style Shading" },
                new StyleTableProperties(
                    new Shading { Val = ShadingPatternValues.Clear, Fill = "D9EAD3" }))
            {
                Type = StyleValues.Table,
                StyleId = styleId,
                CustomStyle = true
            }));

            WordTable table = document.AddTable(1, 2, WordTableStyle.TableGrid);
            table.Edit(t => t.GetFirstChild<TableProperties>()!.TableStyle = new TableStyle { Val = styleId });
            table.Rows[0].Cells[0].Paragraphs[0].Text = "InheritedFill";
            table.Rows[0].Cells[1].Paragraphs[0].Text = "DirectFill";
            table.Rows[0].Cells[1].FillColor = OfficeColor.Parse("F4CCCC");

            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(420),OfficeIMO.OfficeLength.Points(220)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(40))
            });
        }

        string content = ReadPdfPageContent(File.ReadAllBytes(pdfPath));
        Assert.Contains("0.851 0.918 0.827 rg", content);
        Assert.Contains("0.957 0.8 0.8 rg", content);

        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        string text = pdf.GetPage(1).Text;
        Assert.Contains("InheritedFill", text);
        Assert.Contains("DirectFill", text);
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Uses_Table_Style_Conditional_Vertical_Alignment_For_Cells() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeTableStyleConditionalVerticalAlignment.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeTableStyleConditionalVerticalAlignment.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            const string styleId = "NativeTableConditionalVerticalAlignment";
            WordPartXml.EditStyles(document, styles => styles.Append(new Style(
                new StyleName { Val = "Native Table Conditional Vertical Alignment" },
                new TableStyleProperties(
                    new TableStyleConditionalFormattingTableCellProperties(
                        new TableCellVerticalAlignment { Val = TableVerticalAlignmentValues.Bottom }))
                { Type = TableStyleOverrideValues.FirstColumn })
            {
                Type = StyleValues.Table,
                StyleId = styleId,
                CustomStyle = true
            }));

            WordTable table = document.AddTable(2, 2, WordTableStyle.TableGrid);
            table.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(3600) * 635)));
            table.LayoutMode = WordTableLayoutMode.Fixed;
            table.Edit(t => t.GetFirstChild<TableProperties>()!.TableStyle = new TableStyle { Val = styleId });
            table.ConditionalFormattingFirstColumn = true;
            foreach (WordTableRow row in table.Rows) {
                row.Height = global::OfficeIMO.OfficeLength.Points(60D);
                row.AddTableRowProperties().WChild("trHeight").SetAttribute(WordXml.W, "hRule", "exact");
                foreach (WordTableCell cell in row.Cells) {
                    cell.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(1800) * 635)));
                }
            }

            table.Rows[0].Cells[0].Paragraphs[0].Text = "BottomCell";
            table.Rows[0].Cells[1].Paragraphs[0].Text = "TopPeer";
            table.Rows[1].Cells[0].VerticalAlignment = OfficeTextVerticalAlignment.Top;
            table.Rows[1].Cells[0].Paragraphs[0].Text = "DirectTop";
            table.Rows[1].Cells[1].Paragraphs[0].Text = "DirectTopPeer";

            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(420),OfficeIMO.OfficeLength.Points(260)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(30)),
                PdfOptions = { FontFamily = "Helvetica" }
            });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        var words = pdf.GetPage(1).GetWords().ToList();
        var inheritedBottom = Assert.Single(words, word => word.Text == "BottomCell");
        var topPeer = Assert.Single(words, word => word.Text == "TopPeer");
        var directTop = Assert.Single(words, word => word.Text == "DirectTop");
        var directTopPeer = Assert.Single(words, word => word.Text == "DirectTopPeer");

        Assert.True(topPeer.BoundingBox.Bottom > inheritedBottom.BoundingBox.Bottom + 25D,
            $"Expected first-column table style vertical alignment to move inherited cell text lower. Inherited y: {inheritedBottom.BoundingBox.Bottom:0.##}; peer y: {topPeer.BoundingBox.Bottom:0.##}.");
        Assert.InRange(Math.Abs(directTop.BoundingBox.Bottom - directTopPeer.BoundingBox.Bottom), 0D, 5D);
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Uses_Table_Style_Conditional_Paragraph_Formatting_For_Cells() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeTableStyleConditionalParagraphFormatting.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeTableStyleConditionalParagraphFormatting.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            const string styleId = "NativeTableConditionalParagraphFormatting";
            WordPartXml.EditStyles(document, styles => styles.Append(new Style(
                new StyleName { Val = "Native Table Conditional Paragraph Formatting" },
                new TableStyleProperties(
                    new StyleParagraphProperties(
                        new Justification { Val = JustificationValues.Center },
                        new SpacingBetweenLines { After = "560" }))
                { Type = TableStyleOverrideValues.FirstRow })
            {
                Type = StyleValues.Table,
                StyleId = styleId,
                CustomStyle = true
            }));

            WordTable table = document.AddTable(2, 1, WordTableStyle.TableGrid);
            table.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(3600) * 635)));
            table.LayoutMode = WordTableLayoutMode.Fixed;
            table.Edit(t => t.GetFirstChild<TableProperties>()!.TableStyle = new TableStyle { Val = styleId });
            table.ConditionalFormattingFirstRow = true;
            foreach (WordTableRow row in table.Rows) {
                row.Cells[0].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(3600) * 635)));
            }

            table.Rows[0].Cells[0].Paragraphs[0].Text = "CenteredAA";
            table.Rows[1].Cells[0].Paragraphs[0].Text = "BaselineAA";

            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(360),OfficeIMO.OfficeLength.Points(260)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(40)),
                PdfOptions = { FontFamily = "Helvetica" }
            });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        var words = pdf.GetPage(1).GetWords().ToList();
        var centered = Assert.Single(words, word => word.Text == "CenteredAA");
        var baseline = Assert.Single(words, word => word.Text == "BaselineAA");

        Assert.True(centered.BoundingBox.Left > baseline.BoundingBox.Left + 35D,
            $"Expected first-row table style paragraph alignment to center the native table cell text. Centered x: {centered.BoundingBox.Left:0.##}; baseline x: {baseline.BoundingBox.Left:0.##}.");
        Assert.True(centered.BoundingBox.Bottom - baseline.BoundingBox.Bottom > 35D,
            $"Expected first-row table style paragraph spacing to increase the row gap. Gap: {centered.BoundingBox.Bottom - baseline.BoundingBox.Bottom:0.##}.");
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Uses_Table_Style_Conditional_Line_Spacing_For_Cell_Paragraphs() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeTableStyleConditionalLineSpacing.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeTableStyleConditionalLineSpacing.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            const string styleId = "NativeTableConditionalLineSpacing";
            WordPartXml.EditStyles(document, styles => styles.Append(new Style(
                new StyleName { Val = "Native Table Conditional Line Spacing" },
                new TableStyleProperties(
                    new StyleParagraphProperties(
                        new SpacingBetweenLines {
                            After = "0",
                            Line = "600",
                            LineRule = LineSpacingRuleValues.Exact
                        }))
                { Type = TableStyleOverrideValues.FirstRow })
            {
                Type = StyleValues.Table,
                StyleId = styleId,
                CustomStyle = true
            }));

            WordTable table = document.AddTable(2, 1, WordTableStyle.TableGrid);
            table.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(900) * 635)));
            table.LayoutMode = WordTableLayoutMode.Fixed;
            table.Edit(t => t.GetFirstChild<TableProperties>()!.TableStyle = new TableStyle { Val = styleId });
            table.ConditionalFormattingFirstRow = true;
            foreach (WordTableRow row in table.Rows) {
                row.Cells[0].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(900) * 635)));
            }

            table.Rows[0].Cells[0].Paragraphs[0].Text = "TallA TallB";
            table.Rows[1].Cells[0].Paragraphs[0].Text = "PlainA PlainB";

            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(360),OfficeIMO.OfficeLength.Points(260)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(36)),
                PdfOptions = { FontFamily = "Helvetica" }
            });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        var words = pdf.GetPage(1).GetWords().ToList();
        double styledGap = Assert.Single(words, word => word.Text == "TallA").BoundingBox.Bottom -
            Assert.Single(words, word => word.Text == "TallB").BoundingBox.Bottom;
        double plainGap = Assert.Single(words, word => word.Text == "PlainA").BoundingBox.Bottom -
            Assert.Single(words, word => word.Text == "PlainB").BoundingBox.Bottom;

        Assert.True(styledGap > plainGap + 12D,
            $"Expected first-row table style line spacing to increase wrapped native PDF line pitch. Styled gap: {styledGap:0.##}; plain gap: {plainGap:0.##}.");
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Uses_Table_Style_Conditional_Paragraph_Indentation_For_Cells() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeTableStyleConditionalParagraphIndentation.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeTableStyleConditionalParagraphIndentation.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            const string styleId = "NativeTableConditionalParagraphIndentation";
            WordPartXml.EditStyles(document, styles => styles.Append(new Style(
                new StyleName { Val = "Native Table Conditional Paragraph Indentation" },
                new TableStyleProperties(
                    new StyleParagraphProperties(
                        new Indentation {
                            Left = "720"
                        }))
                { Type = TableStyleOverrideValues.FirstRow })
            {
                Type = StyleValues.Table,
                StyleId = styleId,
                CustomStyle = true
            }));

            WordTable table = document.AddTable(2, 1, WordTableStyle.TableGrid);
            table.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(3600) * 635)));
            table.LayoutMode = WordTableLayoutMode.Fixed;
            table.Edit(t => t.GetFirstChild<TableProperties>()!.TableStyle = new TableStyle { Val = styleId });
            table.ConditionalFormattingFirstRow = true;
            foreach (WordTableRow row in table.Rows) {
                row.Cells[0].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(3600) * 635)));
            }

            table.Rows[0].Cells[0].Paragraphs[0].Text = "StyledIndent";
            table.Rows[1].Cells[0].Paragraphs[0].Text = "PlainIndent";

            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(360),OfficeIMO.OfficeLength.Points(240)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(40)),
                PdfOptions = { FontFamily = "Helvetica" }
            });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        var words = pdf.GetPage(1).GetWords().ToList();
        var styled = Assert.Single(words, word => word.Text == "StyledIndent");
        var plain = Assert.Single(words, word => word.Text == "PlainIndent");

        Assert.True(styled.BoundingBox.Left > plain.BoundingBox.Left + 30D,
            $"Expected first-row table style paragraph indentation to move native PDF cell text right. Styled x: {styled.BoundingBox.Left:0.##}; plain x: {plain.BoundingBox.Left:0.##}.");
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Uses_Table_Cell_Paragraph_Indentation() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeTableCellParagraphIndentation.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeTableCellParagraphIndentation.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            WordTable table = document.AddTable(2, 1, WordTableStyle.TableGrid);
            table.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(3000) * 635)));
            table.LayoutMode = WordTableLayoutMode.Fixed;
            foreach (WordTableRow row in table.Rows) {
                row.Cells[0].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(3000) * 635)));
            }

            table.Rows[0].Cells[0].Paragraphs[0].Text = "PlainCellIndent";
            WordParagraph indented = table.Rows[1].Cells[0].Paragraphs[0];
            indented.Text = "IndentedCellIndent";
            indented.IndentStart = global::OfficeIMO.OfficeLength.Points(42D);

            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(360),OfficeIMO.OfficeLength.Points(240)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(40)),
                PdfOptions = { FontFamily = "Helvetica" }
            });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        var words = pdf.GetPage(1).GetWords().ToList();
        var plain = Assert.Single(words, word => word.Text == "PlainCellIndent");
        var indentedWord = Assert.Single(words, word => word.Text == "IndentedCellIndent");

        Assert.True(indentedWord.BoundingBox.Left > plain.BoundingBox.Left + 35D,
            $"Expected Word table-cell paragraph indentation to move native PDF cell text right. Plain x: {plain.BoundingBox.Left:0.##}; indented x: {indentedWord.BoundingBox.Left:0.##}.");
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Preserves_Negative_And_Hanging_Table_Cell_Paragraph_Indents() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeNegativeTableCellParagraphIndents.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeNegativeTableCellParagraphIndents.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            WordTable table = document.AddTable(3, 1, WordTableStyle.TableGrid);
            table.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(600) * 635)));
            table.LayoutMode = WordTableLayoutMode.Fixed;
            foreach (WordTableRow row in table.Rows) {
                row.Cells[0].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(600) * 635)));
            }

            table.Rows[0].Cells[0].Paragraphs[0].Text = "P0";
            WordParagraph negative = table.Rows[1].Cells[0].Paragraphs[0];
            negative.Text = "N0";
            negative.IndentStart = global::OfficeIMO.OfficeLength.Points(-30D);
            negative.IndentEnd = global::OfficeIMO.OfficeLength.Points(-30D);

            WordParagraph hanging = table.Rows[2].Cells[0].Paragraphs[0];
            hanging.Text = "H0 a b c d e f g h i j k l m";
            hanging.HangingIndent = global::OfficeIMO.OfficeLength.Points(36D);

            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(360),OfficeIMO.OfficeLength.Points(300)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(40)),
                PdfOptions = { FontFamily = "Helvetica" }
            });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        var page = pdf.GetPage(1);
        var words = page.GetWords().ToList();
        var plain = Assert.Single(words, word => word.Text == "P0");
        var negativeWord = Assert.Single(words, word => word.Text == "N0");
        Assert.True(plain.BoundingBox.Left - negativeWord.BoundingBox.Left >= 29D,
            $"Expected the negative table-cell paragraph indent to extend text left. Plain x: {plain.BoundingBox.Left:0.##}; negative x: {negativeWord.BoundingBox.Left:0.##}.");

        var hangingLines = words
            .GroupBy(word => Math.Round(word.BoundingBox.Bottom, 1))
            .OrderByDescending(group => group.Key)
            .ToList();
        int firstHangingLine = hangingLines.FindIndex(group => group.Any(word => word.Text == "H0"));
        Assert.InRange(firstHangingLine, 0, hangingLines.Count - 2);
        double firstLineX = hangingLines[firstHangingLine].Min(word => word.BoundingBox.Left);
        double continuationLineX = hangingLines[firstHangingLine + 1].Min(word => word.BoundingBox.Left);
        Assert.True(continuationLineX > firstLineX + 30D,
            $"Expected a table-cell hanging indent without a left indent to preserve the authored first-line extension. First line x: {firstLineX:0.##}; continuation x: {continuationLineX:0.##}.");
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Renders_Table_Cell_Paragraph_Tab_Leaders() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeTableCellParagraphTabs.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeTableCellParagraphTabs.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
            table.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(5200) * 635)));
            table.LayoutMode = WordTableLayoutMode.Fixed;
            table.Rows[0].Cells[0].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(5200) * 635)));

            WordParagraph paragraph = table.Rows[0].Cells[0].Paragraphs[0];
            paragraph.Text = "CellTabRevenue\t42";
            paragraph.AddTabStop(OfficeLength.Points(180), WordTabAlignment.Right, WordTabLeader.Dot);

            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(420),OfficeIMO.OfficeLength.Points(180)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(40)),
                PdfOptions = { FontFamily = "Helvetica" }
            });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        var page = pdf.GetPage(1);
        Assert.Contains("CellTabRevenue", page.Text);
        Assert.Contains("42", page.Text);
        int dotCount = page.Letters.Count(letter => letter.Value == ".");

        Assert.True(dotCount >= 15,
            $"Expected Word table-cell paragraph tab leader dots to render across the tab gap. Dot count: {dotCount}.");
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Uses_Document_Default_Tab_Stop_In_Table_Cell_Paragraphs() {
        (double narrowLeftX, double narrowRightX) = RenderNativeTableCellDefaultTabStop(720, "PdfNativeTableCellDefaultTabStopNarrow");
        (double wideLeftX, double wideRightX) = RenderNativeTableCellDefaultTabStop(2880, "PdfNativeTableCellDefaultTabStopWide");

        Assert.InRange(Math.Abs(wideLeftX - narrowLeftX), 0D, 0.75D);
        Assert.True(wideRightX > narrowRightX + 70D,
            $"Expected wider Word document default tab stop to move implicit table-cell tab text right. Narrow x: {narrowRightX:0.##}; wide x: {wideRightX:0.##}.");
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Uses_DocDefaults_For_Table_Cell_Paragraph_Spacing() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeTableCellParagraphSpacing.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeTableCellParagraphSpacing.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            WordPartXml.EditStyles(document, styles => {
                ParagraphPropertiesBaseStyle paragraphDefaults = styles.DocDefaults!.GetFirstChild<ParagraphPropertiesDefault>()!.GetFirstChild<ParagraphPropertiesBaseStyle>()!;
                paragraphDefaults.GetFirstChild<SpacingBetweenLines>()!.After = "600";
            });

            WordTable table = document.AddTable(2, 1, WordTableStyle.TableGrid);
            table.Edit(t => t.GetFirstChild<TableProperties>()!.TableStyle?.Remove());
            table.Rows[0].Cells[0].Paragraphs[0].Text = "CellSpacingOne";
            table.Rows[1].Cells[0].Paragraphs[0].Text = "CellSpacingTwo";

            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(360),OfficeIMO.OfficeLength.Points(260)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(40))
            });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        var words = pdf.GetPage(1).GetWords().ToList();
        var first = Assert.Single(words, word => word.Text == "CellSpacingOne");
        var second = Assert.Single(words, word => word.Text == "CellSpacingTwo");

        double rowBaselineGap = first.BoundingBox.Bottom - second.BoundingBox.Bottom;
        Assert.True(rowBaselineGap > 40D, $"Expected Word doc-default paragraph spacing to increase native PDF table row height. Gap: {rowBaselineGap}.");
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Uses_Paragraph_Style_For_Table_Cell_Paragraph_Spacing() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeTableCellParagraphStyleSpacing.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeTableCellParagraphStyleSpacing.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            const string styleId = "CellParagraphSpacingStyle";
            WordPartXml.EditStyles(document, styles => styles.Append(new Style(
                new StyleName { Val = "Cell Paragraph Spacing Style" },
                new StyleParagraphProperties(new SpacingBetweenLines { After = "600" }))
            {
                Type = StyleValues.Paragraph,
                StyleId = styleId,
                CustomStyle = true
            }));

            WordTable table = document.AddTable(2, 1, WordTableStyle.TableGrid);
            table.Edit(t => t.GetFirstChild<TableProperties>()!.TableStyle?.Remove());
            table.Rows[0].Cells[0].Paragraphs[0].Text = "StyledCellSpacingOne";
            table.Rows[0].Cells[0].Paragraphs[0].StyleId(styleId);
            table.Rows[1].Cells[0].Paragraphs[0].Text = "StyledCellSpacingTwo";

            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(360),OfficeIMO.OfficeLength.Points(260)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(40))
            });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        var words = pdf.GetPage(1).GetWords().ToList();
        var first = Assert.Single(words, word => word.Text == "StyledCellSpacingOne");
        var second = Assert.Single(words, word => word.Text == "StyledCellSpacingTwo");

        double rowBaselineGap = first.BoundingBox.Bottom - second.BoundingBox.Bottom;
        Assert.True(rowBaselineGap > 40D, $"Expected Word paragraph style spacing to increase native PDF table row height. Gap: {rowBaselineGap}.");
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Collapses_Table_Cell_Adjacent_Paragraph_Spacing() {
        double compactGap = RenderNativeTableCellParagraphSpacingGap("PdfNativeTableCellCompactParagraphSpacing", firstSpacingAfter: 0D, secondSpacingBefore: 0D);
        double beforeOnlyGap = RenderNativeTableCellParagraphSpacingGap("PdfNativeTableCellParagraphSpacingBeforeOnly", firstSpacingAfter: 0D, secondSpacingBefore: 20D);
        double afterOnlyGap = RenderNativeTableCellParagraphSpacingGap("PdfNativeTableCellParagraphSpacingAfterOnly", firstSpacingAfter: 30D, secondSpacingBefore: 0D);
        double collapsedGap = RenderNativeTableCellParagraphSpacingGap("PdfNativeTableCellParagraphSpacingCollapsed", firstSpacingAfter: 30D, secondSpacingBefore: 20D);

        Assert.True(beforeOnlyGap > compactGap + 8D, $"Expected direct Word spacing-before to increase stacked table cell paragraph distance. Compact gap: {compactGap:0.##}; before-only gap: {beforeOnlyGap:0.##}.");
        Assert.InRange(Math.Abs(collapsedGap - afterOnlyGap), 0D, 2D);
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Uses_Character_Style_Font_Size_For_Text_And_Section_Units_For_Cell_Spacing() {
        double gap = RenderNativeTableCellCharacterStyleLineUnitSpacingGap();

        Assert.InRange(gap, 50D, 55D);
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Honors_Table_Cell_Paragraph_Contextual_Spacing() {
        double spacedGap = RenderNativeTableCellContextualParagraphSpacingGap("PdfNativeTableCellContextualOff", contextualSpacing: false);
        double contextualGap = RenderNativeTableCellContextualParagraphSpacingGap("PdfNativeTableCellContextualOn", contextualSpacing: true);

        Assert.True(spacedGap > contextualGap + 16D, $"Expected Word contextual spacing to suppress spacing between same-style table cell paragraphs. Spaced gap: {spacedGap:0.##}; contextual gap: {contextualGap:0.##}.");
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Does_Not_Invent_Table_Cell_Paragraph_Spacing_When_Undeclared() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeTableCellNoImplicitParagraphSpacing.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeTableCellNoImplicitParagraphSpacing.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            WordTable table = document.AddTable(2, 1, WordTableStyle.TableGrid);
            table.Edit(t => t.GetFirstChild<TableProperties>()!.TableStyle?.Remove());
            table.Rows[0].Cells[0].Paragraphs[0].Text = "CompactCellOne";
            table.Rows[1].Cells[0].Paragraphs[0].Text = "CompactCellTwo";

            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(360),OfficeIMO.OfficeLength.Points(220)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(40))
            });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        var words = pdf.GetPage(1).GetWords().ToList();
        var first = Assert.Single(words, word => word.Text == "CompactCellOne");
        var second = Assert.Single(words, word => word.Text == "CompactCellTwo");

        double rowBaselineGap = first.BoundingBox.Bottom - second.BoundingBox.Bottom;
        Assert.InRange(rowBaselineGap, 12D, 30D);
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Uses_TableGrid_Style_Spacing_For_Row_Pitch() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeTableGridRowPitch.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeTableGridRowPitch.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            WordTable table = document.AddTable(3, 1, WordTableStyle.TableGrid);
            table.Rows[0].Cells[0].Paragraphs[0].Text = "Alpha";
            table.Rows[1].Cells[0].Paragraphs[0].Text = "Beta";
            table.Rows[2].Cells[0].Paragraphs[0].Text = "Gamma";

            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(360),OfficeIMO.OfficeLength.Points(260)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(72)),
                PdfOptions = { FontFamily = "Helvetica", ResourcePolicy = PdfCore.PdfResourcePolicy.CreatePortableDeterministic() }
            });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        var words = pdf.GetPage(1).GetWords().ToList();
        var alpha = Assert.Single(words, word => word.Text == "Alpha");
        var beta = Assert.Single(words, word => word.Text == "Beta");
        var gamma = Assert.Single(words, word => word.Text == "Gamma");

        double firstGap = alpha.BoundingBox.Bottom - beta.BoundingBox.Bottom;
        double secondGap = beta.BoundingBox.Bottom - gamma.BoundingBox.Bottom;
        // TableGrid has single spacing. The substituted Helvetica face advances
        // at 1.15 times the document's declared 11pt size, rather than Calibri metrics.
        // The style's half-point border adds a quarter point on each side.
        Assert.Equal(11D * 1.15D + .5D, firstGap, precision: 3);
        Assert.Equal(firstGap, secondGap, precision: 3);
    }

    private (double LeftX, double RightX) RenderNativeTableCellDefaultTabStop(int defaultTabStopTwips, string fileName) {
        string docPath = Path.Combine(_directoryWithFiles, fileName + ".docx");
        string pdfPath = Path.Combine(_directoryWithFiles, fileName + ".pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            document.Settings.DefaultTabStop = OfficeIMO.OfficeLength.Points(defaultTabStopTwips / 20D);
            WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
            table.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(5200) * 635)));
            table.LayoutMode = WordTableLayoutMode.Fixed;
            table.Rows[0].Cells[0].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(5200) * 635)));
            table.Rows[0].Cells[0].Paragraphs[0].Text = "WWW\tDefaultCellTab";

            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(420),OfficeIMO.OfficeLength.Points(180)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(40)),
                PdfOptions = { FontFamily = "Helvetica" }
            });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        var words = pdf.GetPage(1).GetWords().ToList();
        return (
            Assert.Single(words, word => word.Text == "WWW").BoundingBox.Left,
            Assert.Single(words, word => word.Text == "DefaultCellTab").BoundingBox.Left);
    }

    private double RenderNativeTableCellParagraphSpacingGap(string fileNamePrefix, double firstSpacingAfter, double secondSpacingBefore) {
        const string firstMarker = "CellFirst";
        const string secondMarker = "CellSecond";
        string docPath = Path.Combine(_directoryWithFiles, fileNamePrefix + ".docx");
        string pdfPath = Path.Combine(_directoryWithFiles, fileNamePrefix + ".pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
            table.Edit(t => t.GetFirstChild<TableProperties>()!.TableStyle?.Remove());
            table.Rows[0].Cells[0].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(2880) * 635)));
            WordTableCell cell = table.Rows[0].Cells[0];
            cell.Paragraphs[0].Text = firstMarker;
            cell.Paragraphs[0].SpacingAfter = global::OfficeIMO.OfficeLength.Points(firstSpacingAfter);
            WordParagraph second = cell.AddParagraph(secondMarker);
            second.SpacingBefore = global::OfficeIMO.OfficeLength.Points(secondSpacingBefore);
            second.SpacingAfter = global::OfficeIMO.OfficeLength.Zero;

            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(360),OfficeIMO.OfficeLength.Points(260)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(40)),
                PdfOptions = { FontFamily = "Helvetica" }
            });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        var words = pdf.GetPage(1).GetWords().ToList();
        double firstY = Assert.Single(words, word => word.Text == firstMarker).BoundingBox.Bottom;
        double secondY = Assert.Single(words, word => word.Text == secondMarker).BoundingBox.Bottom;
        return firstY - secondY;
    }

    private double RenderNativeTableCellCharacterStyleLineUnitSpacingGap() {
        const string firstMarker = "Alpha";
        const string secondMarker = "Beta";
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeTableCellCharacterStyleLineUnitSpacing.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeTableCellCharacterStyleLineUnitSpacing.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            const string styleId = "NativeTableCellLineUnitCharacterStyle";
            WordPartXml.EditStyles(document, styles => styles.Append(new Style(
                new StyleName { Val = "Native Table Cell Line Unit Character Style" },
                new StyleRunProperties(new FontSize { Val = "64" }))
            {
                Type = StyleValues.Character,
                StyleId = styleId,
                CustomStyle = true
            }));

            WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
            table.Edit(t => t.GetFirstChild<TableProperties>()!.TableStyle?.Remove());
            table.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(3200) * 635)));
            WordTableCell cell = table.Rows[0].Cells[0];
            cell.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(3200) * 635)));
            cell.Paragraphs[0].AddText(firstMarker).CharacterStyleId(styleId);
            cell.Paragraphs[0].SpacingAfter = global::OfficeIMO.OfficeLength.Zero;
            WordParagraph second = cell.AddParagraph(string.Empty);
            second.Edit(p => (p.ParagraphProperties ??= new ParagraphProperties()).Append(new SpacingBetweenLines { BeforeLines = 100 }));
            second.AddText(secondMarker).CharacterStyleId(styleId);
            second.SpacingAfter = global::OfficeIMO.OfficeLength.Zero;

            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(360),OfficeIMO.OfficeLength.Points(260)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(36)),
                PdfOptions = { FontFamily = "Helvetica" }
            });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        var words = pdf.GetPage(1).GetWords().ToList();
        double firstY = Assert.Single(words, word => word.Text == firstMarker).BoundingBox.Bottom;
        double secondY = Assert.Single(words, word => word.Text == secondMarker).BoundingBox.Bottom;
        return firstY - secondY;
    }

    [Fact]
    public void SaveAsPdf_ContextualSpacingComparesTheLastCellParagraphWithTheNextCellButNotTheNextRow() {
        double sameStyleNext = RenderContextualSpacingRowGap(nextCellUsesSameStyle: true, spacedParagraphInLastCell: false);
        double otherStyleNext = RenderContextualSpacingRowGap(nextCellUsesSameStyle: false, spacedParagraphInLastCell: false);
        double lastCell = RenderContextualSpacingRowGap(nextCellUsesSameStyle: true, spacedParagraphInLastCell: true);

        Assert.True(otherStyleNext > sameStyleNext + 25D,
            $"Expected the next cell's same-style first paragraph to suppress the spacing. Same style: {sameStyleNext:0.##}; other style: {otherStyleNext:0.##}.");
        Assert.True(Math.Abs(lastCell - otherStyleNext) < 1D,
            $"Expected the last cell to keep its spacing above a same-style row. Last cell: {lastCell:0.##}; other style: {otherStyleNext:0.##}.");
    }

    [Fact]
    public void SaveAsPdf_ContextualSpacingReadsTheNextCellParagraphInsideAContentControl() {
        static double Gap(bool contextual, bool wrapped) {
            string neighbour = "<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\"/></w:pPr><w:r><w:t>Neighbour</w:t></w:r></w:p>";
            if (wrapped) neighbour = "<w:sdt><w:sdtPr/><w:sdtContent>" + neighbour + "</w:sdtContent></w:sdt>";
            string spaced = "<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"600\"/>" + (contextual ? "<w:contextualSpacing/>" : "") +
                "</w:pPr><w:r><w:t>RowOneMarker</w:t></w:r></w:p>";
            string body = "<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"3000\"/><w:gridCol w:w=\"3000\"/></w:tblGrid>" +
                "<w:tr><w:tc>" + spaced + "</w:tc><w:tc>" + neighbour + "</w:tc></w:tr>" +
                "<w:tr><w:tc><w:p><w:r><w:t>RowTwoMarker</w:t></w:r></w:p></w:tc><w:tc><w:p/></w:tc></w:tr></w:tbl><w:p/>";
            using WordDocument document = LoadReviewMarkupDocument(body);
            using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
            var words = pdf.GetPage(1).GetWords().ToList();
            return Assert.Single(words, word => word.Text == "RowOneMarker").BoundingBox.Bottom -
                Assert.Single(words, word => word.Text == "RowTwoMarker").BoundingBox.Bottom;
        }

        double wrapped = Gap(contextual: true, wrapped: true);
        Assert.Equal(Gap(contextual: true, wrapped: false), wrapped, 1);
        Assert.True(Gap(contextual: false, wrapped: true) > wrapped + 25D);
    }

    [Theory]
    [InlineData(true, false, 0D)]
    [InlineData(false, false, 30D)]
    [InlineData(true, true, 0D)]
    [InlineData(true, true, 30D, "Custom")]
    public void SaveAsPdf_ContextualSpacingComparesParagraphsAroundATable(bool contextual, bool afterTable, double expected, string style = "Normal") {
        // The end of a row counts as a paragraph of the default style.
        string Paragraph(string text, bool spaced, bool contextual) => "<w:p><w:pPr><w:pStyle w:val=\"" + style + "\"/><w:spacing w:before=\"0\" w:after=\"" + (spaced ? 600 : 0) +
            "\"/>" + (contextual ? "<w:contextualSpacing/>" : "") + "</w:pPr><w:r><w:t>" + text + "</w:t></w:r></w:p>";
        double Gap(bool spaced) {
            // Only the paragraph before the table, or the one in its last cell, carries the space.
            string body = Paragraph("Above", spaced && !afterTable, contextual) +
                "<w:tbl><w:tblPr><w:tblW w:w=\"3000\" w:type=\"dxa\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"3000\"/></w:tblGrid><w:tr><w:tc>" +
                Paragraph("Cell", spaced && afterTable, contextual) + "</w:tc></w:tr></w:tbl>" + Paragraph("Below", false, contextual);
            using WordDocument document = LoadReviewMarkupDocument(body);
            WordPartXml.EditStyles(document, styles => styles.Append(new Style(new StyleName { Val = "Custom" }) {
                Type = StyleValues.Paragraph, StyleId = "Custom", CustomStyle = true
            }));
            using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
            var words = pdf.GetPage(1).GetWords().ToList();
            return Assert.Single(words, word => word.Text == "Above").Letters[0].StartBaseLine.Y -
                Assert.Single(words, word => word.Text == "Below").Letters[0].StartBaseLine.Y;
        }

        Assert.Equal(expected, Gap(spaced: true) - Gap(spaced: false), 1);
    }

    // Content controls, custom XML and bookmarks do not come between the paragraphs that Word compares.
    [Theory]
    [InlineData("<w:tr><w:tc>{0}</w:tc></w:tr>")]
    [InlineData("<w:tr><w:tc><w:bookmarkStart w:id=\"1\" w:name=\"mark\"/>{0}<w:bookmarkEnd w:id=\"1\"/></w:tc></w:tr>")]
    [InlineData("<w:tr><w:tc><w:sdt><w:sdtContent>{0}</w:sdtContent></w:sdt></w:tc></w:tr>")]
    [InlineData("<w:tr><w:sdt><w:sdtContent><w:tc>{0}</w:tc></w:sdtContent></w:sdt></w:tr>")]
    [InlineData("<w:tr><w:customXml w:element=\"part\"><w:tc>{0}</w:tc></w:customXml></w:tr>")]
    [InlineData("<w:sdt><w:sdtContent><w:tr><w:tc>{0}</w:tc></w:tr></w:sdtContent></w:sdt>")]
    public void SaveAsPdf_ContextualSpacingIgnoresWhatWrapsTheParagraphs(string row) {
        double Gap(int spacing) {
            string Spaced(string text) => "<w:p><w:pPr><w:spacing w:before=\"" + spacing + "\" w:after=\"" + spacing + "\"/><w:contextualSpacing/></w:pPr><w:r><w:t>" + text + "</w:t></w:r></w:p>";
            using WordDocument document = LoadReviewMarkupDocument(Spaced("Above") + "<w:tbl><w:tblPr><w:tblW w:w=\"3000\" w:type=\"dxa\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"3000\"/></w:tblGrid>" +
                string.Format(row, Spaced("One")) + string.Format(row, Spaced("Two")) + "</w:tbl>" + Spaced("Below"));
            using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
            var words = pdf.GetPage(1).GetWords().ToList();
            Assert.Equal(4, words.Count);
            return words.Max(word => word.Letters[0].StartBaseLine.Y) - words.Min(word => word.Letters[0].StartBaseLine.Y);
        }

        Assert.Equal(Gap(0), Gap(200), 1);
    }

    // Row one holds the spaced paragraph (30pt after, contextual) in the first or the last cell; row two starts with the same style.
    private static double RenderContextualSpacingRowGap(bool nextCellUsesSameStyle, bool spacedParagraphInLastCell) {
        using WordDocument document = WordDocument.Create();
        WordPartXml.EditStyles(document, styles => {
            styles.Append(new Style(new StyleName { Val = "Spaced contextual" },
                new StyleParagraphProperties(new SpacingBetweenLines { Before = "0", After = "600" }, new ContextualSpacing())) {
                Type = StyleValues.Paragraph, StyleId = "SpacedContextual", CustomStyle = true
            });
            styles.Append(new Style(new StyleName { Val = "Plain cell" },
                new StyleParagraphProperties(new SpacingBetweenLines { Before = "0", After = "0" })) {
                Type = StyleValues.Paragraph, StyleId = "PlainCell", CustomStyle = true
            });
        });

        WordTable table = document.AddTable(2, 2, WordTableStyle.TableGrid);
        WordParagraph spaced = table.Rows[0].Cells[spacedParagraphInLastCell ? 1 : 0].Paragraphs[0];
        spaced.Text = "RowOneMarker";
        spaced.StyleId("SpacedContextual");
        WordParagraph other = table.Rows[0].Cells[spacedParagraphInLastCell ? 0 : 1].Paragraphs[0];
        other.Text = "Neighbour";
        other.StyleId(nextCellUsesSameStyle ? "SpacedContextual" : "PlainCell");
        // The neighbour carries no spacing of its own, so only the marker paragraph's spacing can raise the row.
        other.SpacingAfter = global::OfficeIMO.OfficeLength.Zero;
        WordParagraph rowTwo = table.Rows[1].Cells[0].Paragraphs[0];
        rowTwo.Text = "RowTwoMarker";
        rowTwo.StyleId("SpacedContextual");
        table.Rows[1].Cells[1].Paragraphs[0].StyleId("PlainCell");

        byte[] bytes = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false, PdfOptions = { FontFamily = "Helvetica" } }).ToBytes();
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        var words = pdf.GetPage(1).GetWords().ToList();
        double first = Assert.Single(words, word => word.Text == "RowOneMarker").BoundingBox.Bottom;
        double second = Assert.Single(words, word => word.Text == "RowTwoMarker").BoundingBox.Bottom;
        return first - second;
    }

    private double RenderNativeTableCellContextualParagraphSpacingGap(string fileNamePrefix, bool contextualSpacing) {
        const string firstMarker = "CellContextFirst";
        const string secondMarker = "CellContextSecond";
        string docPath = Path.Combine(_directoryWithFiles, fileNamePrefix + ".docx");
        string pdfPath = Path.Combine(_directoryWithFiles, fileNamePrefix + ".pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            const string styleId = "CellContextualSpacingStyle";
            var styleParagraphProperties = new StyleParagraphProperties(
                new SpacingBetweenLines { After = "600" });
            if (contextualSpacing) {
                styleParagraphProperties.Append(new ContextualSpacing());
            }

            WordPartXml.EditStyles(document, styles => styles.Append(new Style(
                new StyleName { Val = "Cell Contextual Spacing Style" },
                styleParagraphProperties)
            {
                Type = StyleValues.Paragraph,
                StyleId = styleId,
                CustomStyle = true
            }));

            WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
            table.Edit(t => t.GetFirstChild<TableProperties>()!.TableStyle?.Remove());
            table.Rows[0].Cells[0].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(2880) * 635)));
            WordTableCell cell = table.Rows[0].Cells[0];
            cell.Paragraphs[0].Text = firstMarker;
            cell.Paragraphs[0].StyleId(styleId);
            cell.AddParagraph(secondMarker).StyleId(styleId);

            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(360),OfficeIMO.OfficeLength.Points(260)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(40)),
                PdfOptions = { FontFamily = "Helvetica" }
            });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        var words = pdf.GetPage(1).GetWords().ToList();
        double firstY = Assert.Single(words, word => word.Text == firstMarker).BoundingBox.Bottom;
        double secondY = Assert.Single(words, word => word.Text == secondMarker).BoundingBox.Bottom;
        return firstY - secondY;
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Renders_Table_Cell_Hyperlink() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeLinkedTable.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeLinkedTable.pdf");
        const string linkUri = "https://evotec.xyz/native-table-link";

        using (WordDocument document = WordDocument.Create(docPath)) {
            WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
            WordTableCell cell = table.Rows[0].Cells[0];
            WordParagraph linkParagraph = cell.Paragraphs[0].AddHyperlink("Native table link", new Uri(linkUri), new WordHyperlinkOptions { ApplyStyle = true, Tooltip = "Native table link metadata" }).Paragraph;
            linkParagraph.Hyperlink!.Anchor = "IgnoredWhenExternalUriExists";

            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false
            });
        }

        byte[] bytes = File.ReadAllBytes(pdfPath);
        using (PdfPigDocument pdf = PdfPigDocument.Open(bytes)) {
            string text = string.Concat(pdf.GetPages().Select(page => page.Text));
            Assert.Contains("Native table link", text);
        }

        PdfCore.PdfDocumentInfo info = PdfCore.PdfInspector.Inspect(bytes);
        PdfCore.PdfLinkAnnotation link = Assert.Single(info.LinkAnnotations);
        Assert.Equal(linkUri, link.Uri);
        Assert.Equal("Native table link metadata", link.Contents);
        Assert.Equal(new[] { linkUri }, info.LinkUris);
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Renders_Table_Cell_Alignment() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeAlignedTable.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeAlignedTable.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            WordTable table = document.AddTable(1, 3, WordTableStyle.TableGrid);
            WordTableCell leftCell = table.Rows[0].Cells[0];
            WordTableCell centerCell = table.Rows[0].Cells[1];
            WordTableCell rightCell = table.Rows[0].Cells[2];

            leftCell.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(1440) * 635)));
            centerCell.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(1440) * 635)));
            rightCell.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(1440) * 635)));

            leftCell.Paragraphs[0].Text = "TOP";
            leftCell.AddParagraph("PAD");
            leftCell.AddParagraph("PAD");
            leftCell.Paragraphs[0].Alignment = OfficeAlignment.Left;
            leftCell.Paragraphs[1].Alignment = OfficeAlignment.Left;
            leftCell.Paragraphs[2].Alignment = OfficeAlignment.Left;
            leftCell.VerticalAlignment = OfficeTextVerticalAlignment.Top;

            centerCell.Paragraphs[0].Text = "MID";
            centerCell.Paragraphs[0].Alignment = OfficeAlignment.Center;
            centerCell.VerticalAlignment = OfficeTextVerticalAlignment.Center;

            rightCell.Paragraphs[0].Text = "END";
            rightCell.Paragraphs[0].Alignment = OfficeAlignment.Right;
            rightCell.VerticalAlignment = OfficeTextVerticalAlignment.Bottom;

            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false
            });
        }

        byte[] bytes = File.ReadAllBytes(pdfPath);
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        var words = pdf.GetPage(1).GetWords().ToList();
        var top = Assert.Single(words, word => word.Text == "TOP");
        var mid = Assert.Single(words, word => word.Text == "MID");
        var end = Assert.Single(words, word => word.Text == "END");

        const double columnWidth = 72D;
        double firstColumnLeft = top.BoundingBox.Left - 4D;
        double secondColumnLeft = firstColumnLeft + columnWidth;
        double thirdColumnLeft = secondColumnLeft + columnWidth;

        Assert.InRange(top.BoundingBox.Left, firstColumnLeft + 3D, firstColumnLeft + 8D);
        Assert.InRange(mid.BoundingBox.Left, secondColumnLeft + 20D, secondColumnLeft + 36D);
        Assert.InRange(end.BoundingBox.Right, thirdColumnLeft + columnWidth - 8D, thirdColumnLeft + columnWidth - 2D);
        Assert.True(top.BoundingBox.Bottom > mid.BoundingBox.Bottom + 8D);
        Assert.True(mid.BoundingBox.Bottom > end.BoundingBox.Bottom + 8D);
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Renders_Table_Cell_Mixed_Paragraph_Alignment() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeMixedParagraphAlignedTable.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeMixedParagraphAlignedTable.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
            WordTableCell cell = table.Rows[0].Cells[0];
            cell.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(2880) * 635)));
            cell.Paragraphs[0].Text = "LeftMix";
            cell.Paragraphs[0].Alignment = OfficeAlignment.Left;
            WordParagraph center = cell.AddParagraph("CenterMix");
            center.Alignment = OfficeAlignment.Center;
            WordParagraph right = cell.AddParagraph("RightMix");
            right.Alignment = OfficeAlignment.Right;

            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(360),OfficeIMO.OfficeLength.Points(240)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(40))
            });
        }

        byte[] bytes = File.ReadAllBytes(pdfPath);
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        var words = pdf.GetPage(1).GetWords().ToList();
        var left = Assert.Single(words, word => word.Text == "LeftMix");
        var centerWord = Assert.Single(words, word => word.Text == "CenterMix");
        var rightWord = Assert.Single(words, word => word.Text == "RightMix");

        double cellLeft = left.BoundingBox.Left - 4D;
        double cellRight = cellLeft + 144D;
        double cellCenter = (cellLeft + cellRight) / 2D;

        Assert.InRange(left.BoundingBox.Left, cellLeft + 3D, cellLeft + 8D);
        Assert.InRange((centerWord.BoundingBox.Left + centerWord.BoundingBox.Right) / 2D, cellCenter - 8D, cellCenter + 8D);
        Assert.InRange(rightWord.BoundingBox.Right, cellRight - 8D, cellRight - 2D);
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Renders_Table_Cell_Style_Alignment() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeStyleAlignedTable.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeStyleAlignedTable.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            const string centerStyleId = "NativeTableCenterStyle";
            const string rightStyleId = "NativeTableRightStyle";
            WordPartXml.EditStyles(document, styles => styles.Append(
                new Style(
                    new StyleName { Val = "Native Table Center Style" },
                    new BasedOn { Val = "Normal" },
                    new StyleParagraphProperties(new Justification {
                        Val = JustificationValues.Center
                    }))
                {
                    Type = StyleValues.Paragraph,
                    StyleId = centerStyleId,
                    CustomStyle = true
                },
                new Style(
                    new StyleName { Val = "Native Table Right Style" },
                    new BasedOn { Val = "Normal" },
                    new StyleParagraphProperties(new Justification {
                        Val = JustificationValues.Right
                    }))
                {
                    Type = StyleValues.Paragraph,
                    StyleId = rightStyleId,
                    CustomStyle = true
                }));

            WordTable table = document.AddTable(1, 3, WordTableStyle.TableGrid);
            WordTableCell leftCell = table.Rows[0].Cells[0];
            WordTableCell centerCell = table.Rows[0].Cells[1];
            WordTableCell rightCell = table.Rows[0].Cells[2];

            leftCell.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(1440) * 635)));
            centerCell.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(1440) * 635)));
            rightCell.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(1440) * 635)));

            leftCell.Paragraphs[0].Text = "SLEFT";
            centerCell.Paragraphs[0].Text = "SMID";
            centerCell.Paragraphs[0].StyleId(centerStyleId);
            rightCell.Paragraphs[0].Text = "SEND";
            rightCell.Paragraphs[0].StyleId(rightStyleId);

            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false
            });
        }

        byte[] bytes = File.ReadAllBytes(pdfPath);
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        var words = pdf.GetPage(1).GetWords().ToList();
        var left = Assert.Single(words, word => word.Text == "SLEFT");
        var center = Assert.Single(words, word => word.Text == "SMID");
        var right = Assert.Single(words, word => word.Text == "SEND");

        const double columnWidth = 72D;
        double firstColumnLeft = left.BoundingBox.Left - 4D;
        double secondColumnLeft = firstColumnLeft + columnWidth;
        double thirdColumnLeft = secondColumnLeft + columnWidth;

        Assert.InRange(left.BoundingBox.Left, firstColumnLeft + 3D, firstColumnLeft + 8D);
        Assert.InRange(center.BoundingBox.Left, secondColumnLeft + 20D, secondColumnLeft + 36D);
        Assert.InRange(right.BoundingBox.Right, thirdColumnLeft + columnWidth - 8D, thirdColumnLeft + columnWidth - 2D);
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Renders_Table_Cell_NonUniform_Alignment() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeNonUniformAlignedTable.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeNonUniformAlignedTable.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            WordTable table = document.AddTable(2, 2, WordTableStyle.TableGrid);
            foreach (WordTableRow row in table.Rows) {
                row.Height = global::OfficeIMO.OfficeLength.Points(55D);
                foreach (WordTableCell cell in row.Cells) {
                    cell.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(1440) * 635)));
                }
            }

            table.Rows[0].Cells[0].Paragraphs[0].Text = "TopPeer";
            table.Rows[0].Cells[1].Paragraphs[0].Text = "Left2";
            table.Rows[0].Cells[1].Paragraphs[0].Alignment = OfficeAlignment.Left;
            table.Rows[0].Cells[1].VerticalAlignment = OfficeTextVerticalAlignment.Top;

            table.Rows[1].Cells[0].Paragraphs[0].Text = "TopCell";
            table.Rows[1].Cells[0].VerticalAlignment = OfficeTextVerticalAlignment.Top;
            table.Rows[1].Cells[1].Paragraphs[0].Text = "R2";
            table.Rows[1].Cells[1].Paragraphs[0].Alignment = OfficeAlignment.Right;
            table.Rows[1].Cells[1].VerticalAlignment = OfficeTextVerticalAlignment.Bottom;

            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(360),OfficeIMO.OfficeLength.Points(260)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(30))
            });
        }

        byte[] bytes = File.ReadAllBytes(pdfPath);
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        var words = pdf.GetPage(1).GetWords().ToList();
        var leftPeer = Assert.Single(words, word => word.Text == "Left2");
        var topCell = Assert.Single(words, word => word.Text == "TopCell");
        var rightBottom = Assert.Single(words, word => word.Text == "R2");

        Assert.True(rightBottom.BoundingBox.Left > leftPeer.BoundingBox.Left + 35D, $"Expected non-uniform right-aligned cell to move right. Left2 x: {leftPeer.BoundingBox.Left}; R2 x: {rightBottom.BoundingBox.Left}.");
        Assert.True(topCell.BoundingBox.Bottom > rightBottom.BoundingBox.Bottom + 20D, $"Expected non-uniform bottom-aligned cell to move down inside the same row. TopCell bottom: {topCell.BoundingBox.Bottom}; R2 bottom: {rightBottom.BoundingBox.Bottom}.");
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Renders_Table_Merged_Cells() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeMergedTable.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeMergedTable.pdf");
        const string horizontalUri = "https://evotec.xyz/native-table-column-span";
        const string verticalUri = "https://evotec.xyz/native-table-row-span";

        using (WordDocument document = WordDocument.Create(docPath)) {
            WordTable table = document.AddTable(3, 3, WordTableStyle.TableGrid);
            foreach (WordTableRow row in table.Rows) {
                foreach (WordTableCell cell in row.Cells) {
                    cell.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(1440) * 635)));
                }
            }

            table.Rows[0].Cells[0].Paragraphs[0].AddHyperlink("Across", new Uri(horizontalUri), new WordHyperlinkOptions { ApplyStyle = true, Tooltip = "Column span metadata" });
            table.Rows[0].Cells[0].Paragraphs[0].Alignment = OfficeAlignment.Center;
            table.Rows[0].Cells[2].Paragraphs[0].Text = "TopTail";

            table.Rows[1].Cells[0].Paragraphs[0].AddHyperlink("Tall", new Uri(verticalUri), new WordHyperlinkOptions { ApplyStyle = true, Tooltip = "Row span metadata" });
            table.Rows[1].Cells[0].VerticalAlignment = OfficeTextVerticalAlignment.Center;
            table.Rows[1].Cells[1].Paragraphs[0].Text = "Upper";
            table.Rows[1].Cells[2].Paragraphs[0].Text = "UpperTail";
            table.Rows[2].Cells[1].Paragraphs[0].Text = "Lower";
            table.Rows[2].Cells[2].Paragraphs[0].Text = "LowerTail";

            table.Rows[0].Cells[0].MergeHorizontally(1);
            table.Rows[1].Cells[0].MergeVertically(1);

            Assert.Equal(2, table.Rows[0].Cells[0].ColumnSpan);
            Assert.Equal(2, table.Rows[1].Cells[0].RowSpan);

            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false
            });
        }

        byte[] bytes = File.ReadAllBytes(pdfPath);
        using (PdfPigDocument pdf = PdfPigDocument.Open(bytes)) {
            string text = string.Concat(pdf.GetPages().Select(page => page.Text));
            Assert.Contains("Across", text);
            Assert.Contains("Tall", text);
            Assert.Contains("TopTail", text);
            Assert.Contains("Upper", text);
            Assert.Contains("Lower", text);
        }

        PdfCore.PdfDocumentInfo info = PdfCore.PdfInspector.Inspect(bytes);
        PdfCore.PdfLinkAnnotation horizontal = Assert.Single(info.LinkAnnotations, link => link.Uri == horizontalUri);
        PdfCore.PdfLinkAnnotation vertical = Assert.Single(info.LinkAnnotations, link => link.Uri == verticalUri);
        Assert.Equal(2, info.LinkAnnotations.Count);
        Assert.Equal("Column span metadata", horizontal.Contents);
        Assert.Equal("Row span metadata", vertical.Contents);
        using PdfPigDocument mergedPdf = PdfPigDocument.Open(bytes);
        var mergedWords = mergedPdf.GetPage(1).GetWords().ToList();
        var across = Assert.Single(mergedWords, word => word.Text == "Across");
        var tall = Assert.Single(mergedWords, word => word.Text == "Tall");
        var topTail = Assert.Single(mergedWords, word => word.Text == "TopTail");
        var upper = Assert.Single(mergedWords, word => word.Text == "Upper");
        var lower = Assert.Single(mergedWords, word => word.Text == "Lower");

        // Merged-cell layout and text hyperlinks are separate contracts. Word
        // links only these runs, so blank merged-cell space stays unlinked.
        Assert.True(across.BoundingBox.Right > upper.BoundingBox.Left);
        Assert.True(across.BoundingBox.Centroid.X < topTail.BoundingBox.Left);
        Assert.Equal(upper.BoundingBox.Left, lower.BoundingBox.Left, precision: 2);
        Assert.Equal((upper.Letters[0].StartBaseLine.Y + lower.Letters[0].StartBaseLine.Y) / 2,
            tall.Letters[0].StartBaseLine.Y, precision: 2);
        Assert.All(across.Letters, letter => Assert.True(Contains(horizontal,
            letter.BoundingBox.Centroid.X, letter.BoundingBox.Centroid.Y)));
        Assert.All(tall.Letters, letter => Assert.True(Contains(vertical,
            letter.BoundingBox.Centroid.X, letter.BoundingBox.Centroid.Y)));
        Assert.All(mergedWords.Where(word => word.Text != "Across" && word.Text != "Tall"),
            word => Assert.DoesNotContain(info.LinkAnnotations, link => Contains(link,
                word.BoundingBox.Centroid.X, word.BoundingBox.Centroid.Y)));
        Assert.DoesNotContain(info.LinkAnnotations, link => Contains(link,
            tall.BoundingBox.Right, across.BoundingBox.Centroid.Y));
        // Probe the blank gap beside the linked run, not another row's font metrics.
        Assert.True(tall.BoundingBox.Right < upper.BoundingBox.Left);
        Assert.DoesNotContain(info.LinkAnnotations, link => Contains(link,
            (tall.BoundingBox.Right + upper.BoundingBox.Left) / 2, tall.BoundingBox.Centroid.Y));

        static bool Contains(PdfCore.PdfLinkAnnotation link, double x, double y) =>
            x >= link.X1 && x <= link.X2 && y >= link.Y1 && y <= link.Y2;
    }
}
