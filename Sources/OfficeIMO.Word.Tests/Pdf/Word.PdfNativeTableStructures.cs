using OfficeIMO.Word.OpenXml;
using OfficeIMO.OpenXml.Internal;
using DocumentFormat.OpenXml;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfCore = OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData("start", false, false)]
    [InlineData("end", false, false)]
    [InlineData("start", true, false)]
    [InlineData("end", true, false)]
    [InlineData("start", false, true)]
    [InlineData("end", false, true)]
    [InlineData("start", true, true)]
    [InlineData("end", true, true)]
    public void SaveAsPdf_LogicalTableAlignmentUsesEffectiveDirection(string token, bool rightToLeft, bool inherited) {
        using WordDocument document = WordDocument.Create();
        WordTable left = AddNativeInputTable(document, "PhysicalLeft");
        left.Alignment = OfficeHorizontalAlignment.Left;
        WordTable right = AddNativeInputTable(document, "PhysicalRight");
        right.Alignment = OfficeHorizontalAlignment.Right;
        WordTable logical = AddNativeInputTable(document, "LogicalCell");
        logical.Edit(t => t.TableProperties!.AddChild(new W.BiDiVisual { Val = rightToLeft ? W.OnOffOnlyValues.On : W.OnOffOnlyValues.Off }, true));
        W.TableJustification declaration = new();
        declaration.SetAttribute(new OpenXmlAttribute("w", "val", "http://schemas.openxmlformats.org/wordprocessingml/2006/main", token));
        if (inherited) {
            WordPartXml.EditStyles(document, styles => styles.Append(new W.Style(
                new W.StyleName { Val = "Logical alignment" },
                new W.BasedOn { Val = "TableGrid" },
                new W.StyleTableProperties(declaration)) {
                    Type = W.StyleValues.Table, StyleId = "LogicalAlignment"
                }));
            logical.Edit(t => {
                t.TableProperties!.TableStyle = new W.TableStyle { Val = "LogicalAlignment" };
                t.TableProperties.TableJustification = null;
            });
        } else {
            logical.Edit(t => t.TableProperties!.TableJustification = declaration);
            Assert.Equal((token == "end") != rightToLeft ? OfficeHorizontalAlignment.Right : OfficeHorizontalAlignment.Left,
                logical.Alignment);
        }

        using WordDocument loaded = WordDocument.Load(new MemoryStream(document.ToBytes()));
        using PdfPigDocument pdf = PdfPigDocument.Open(loaded.ToPdf(NativeInputTableOptions()).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var page = Assert.Single(pdf.GetPages());
        double logicalX = Assert.Single(page.GetWords(), word => word.Text == "LogicalCell").BoundingBox.Left;
        bool alignRight = (token == "end") != rightToLeft;
        string referenceText = alignRight ? "PhysicalRight" : "PhysicalLeft";
        double referenceX = Assert.Single(page.GetWords(), word => word.Text == referenceText).BoundingBox.Left;
        Assert.Equal(referenceX, logicalX, 2);
        System.Xml.Linq.XNamespace wordNs = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        System.Xml.Linq.XElement justification = inherited
            ? System.Xml.Linq.XElement.Parse(WordPartXml.Styles(loaded).OuterXml).Elements(wordNs + "style")
                .Single(style => (string?)style.Attribute(wordNs + "styleId") == "LogicalAlignment").Element(wordNs + "tblPr")!.Element(wordNs + "jc")!
            : System.Xml.Linq.XElement.Parse(loaded.Tables.Last().Xml().OuterXml).Element(wordNs + "tblPr")!.Element(wordNs + "jc")!;
        Assert.Equal(token, (string?)justification.Attribute(wordNs + "val"));
    }

    [Theory]
    [InlineData("body", false)]
    [InlineData("header", false)]
    [InlineData("footer", false)]
    [InlineData("body", true)]
    [InlineData("header", true)]
    [InlineData("footer", true)]
    public void SaveAsPdf_ContentControlCellsRetainTableGridAndStoryText(string storyKind, bool wrappedRow) {
        using WordDocument document = WordDocument.Create();
        WordHeaderFooter? story = storyKind == "header" ? document.PageSetup.Header :
            storyKind == "footer" ? document.PageSetup.Footer : null;
        WordTable table = story == null ? document.AddTable(1, 2, WordTableStyle.TableGrid) : story.AddTable(1, 2, WordTableStyle.TableGrid);
        ConfigureNativeInputTable(table, 4000);
        table.GridColumnWidths = new List<int> { 1600, 2400 }.Select(value => global::OfficeIMO.OfficeLength.Emus(checked((long)value * 635))).ToList();
        table.Rows[0].Cells[0].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(1600) * 635)));
        table.Rows[0].Cells[1].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(2400) * 635)));
        table.Rows[0].Cells[0].Paragraphs[0].Text = "LeftCell";
        table.Rows[0].Cells[1].Paragraphs[0].Text = "ControlledCell";
        table.Rows[0].Cells[1].VerticalAlignment = OfficeTextVerticalAlignment.Bottom;
        table.Rows[0].Edit(row => {
            W.TableCell controlled = row.Elements<W.TableCell>().ElementAt(1);
            row.ReplaceChild(new W.SdtCell(new W.SdtProperties(new W.Tag { Val = "inert-cell" }),
                new W.SdtContentCell((W.TableCell)controlled.CloneNode(true))), controlled);
        });
        if (wrappedRow) {
            OfficeXmlNode row = table.Rows[0].RowNode;
            var control = new W.SdtRow(new W.SdtProperties(new W.Tag { Val = "inert-row" }), new W.SdtContentRow());
            OfficeXmlNode inserted = row.Parent.InsertBefore(WordNodeXml.Node(control), row);
            inserted.WChild("sdtContent").Append(row.Clone());
            row.Remove();
        }
        document.AddParagraph("BodyMarker");

        using WordDocument loaded = WordDocument.Load(new MemoryStream(document.ToBytes()));
        WordTable loadedTable = storyKind == "header" ? loaded.Sections[0].ResolveDefaultHeader()!.Tables.Single() :
            storyKind == "footer" ? loaded.Sections[0].ResolveDefaultFooter()!.Tables.Single() : loaded.Tables.Single();
        Assert.Equal(2, Assert.Single(loadedTable.Rows).Cells.Count);
        Assert.Equal(new[] { "LeftCell", "ControlledCell" }, loadedTable.Rows[0].Cells.Select(cell => cell.Paragraphs[0].Text));
        using PdfPigDocument pdf = PdfPigDocument.Open(loaded.ToPdf(NativeInputTableOptions()).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var page = Assert.Single(pdf.GetPages());
        var leftWord = Assert.Single(page.GetWords(), word => word.Text == "LeftCell");
        var controlledWord = Assert.Single(page.GetWords(), word => word.Text == "ControlledCell");
        Assert.InRange(controlledWord.BoundingBox.Left - leftWord.BoundingBox.Left, 79.9, 80.1);
        Assert.Contains("BodyMarker", page.Text);
        Assert.Single(loadedTable.Xml().Descendants<W.SdtCell>());
        Assert.Equal(wrappedRow ? 1 : 0, loadedTable.Xml().Elements<W.SdtRow>().Count());
    }

    [Fact]
    public void ContentControlCellSpansUseLogicalRowCellsAndExcludeNestedTables() {
        using WordDocument document = WordDocument.Create();
        WordTable table = document.AddTable(2, 2, WordTableStyle.TableGrid);
        ConfigureNativeInputTable(table, 4000);
        table.GridColumnWidths = new List<int> { 2000, 2000 }.Select(value => global::OfficeIMO.OfficeLength.Emus(checked((long)value * 635))).ToList();
        WordTableCell anchor = table.Rows[0].Cells[0];
        anchor.VerticalMerge = WordCellMerge.Restart;
        anchor.Paragraphs[0].Text = "MergedAnchor";
        table.Rows[1].Cells[0].VerticalMerge = WordCellMerge.Continue;
        foreach (WordTableRow row in table.Rows) {
            row.Edit(markup => {
                W.TableCell first = markup.Elements<W.TableCell>().First();
                markup.ReplaceChild(new W.SdtCell(new W.SdtContentCell((W.TableCell)first.CloneNode(true))), first);
            });
        }
        WordTable nested = table.Rows[0].Cells[1].AddTable(1, 3, WordTableStyle.TableGrid);
        nested.Rows[0].Cells[0].Paragraphs[0].Text = "NestedMarker";
        WordTableCell reloadedAnchor = table.Rows[0].Cells[0];
        Assert.Equal(2, reloadedAnchor.RowSpan);
        Assert.Equal(2, table.Rows[0].Cells.Count);
        Assert.Equal(3, Assert.Single(table.Rows[0].Cells[1].DirectNestedTables).Rows[0].Cells.Count);
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(NativeInputTableOptions()).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        string text = string.Concat(pdf.GetPages().Select(page => page.Text));
        Assert.Equal(1, text.Split(new[] { "MergedAnchor" }, StringSplitOptions.None).Length - 1);
        Assert.Equal(1, text.Split(new[] { "NestedMarker" }, StringSplitOptions.None).Length - 1);
    }

    private static WordTable AddNativeInputTable(WordDocument document, string marker) {
        WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
        ConfigureNativeInputTable(table, 2000);
        table.Rows[0].Cells[0].Paragraphs[0].Text = marker;
        return table;
    }

    private static void ConfigureNativeInputTable(WordTable table, int width) {
        table.LayoutMode = WordTableLayoutMode.Fixed;
        table.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(width) * 635)));
        table.GridColumnWidths = new List<int> { width }.Select(value => global::OfficeIMO.OfficeLength.Emus(checked((long)value * 635))).ToList();
        foreach (WordTableRow row in table.Rows) {
            foreach (WordTableCell cell in row.Cells) {
                cell.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(width / row.Cells.Count) * 635)));
                cell.PaddingLeft = global::OfficeIMO.OfficeLength.Zero;
                cell.PaddingRight = global::OfficeIMO.OfficeLength.Zero;
                cell.Paragraphs[0].FontFamily = "Arial";
                cell.Paragraphs[0].FontSize = global::OfficeIMO.OfficeLength.Points(10);
                cell.Paragraphs[0].SpacingBefore = global::OfficeIMO.OfficeLength.Zero;
                cell.Paragraphs[0].SpacingAfter = global::OfficeIMO.OfficeLength.Zero;
            }
        }
    }

    private static WordPdfExportOptions NativeInputTableOptions() => new WordPdfExportOptions {
        IncludePageNumbers = false,
        PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(400),OfficeIMO.OfficeLength.Points(500)),
        Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(40))
    };
}
