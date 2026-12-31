using DocumentFormat.OpenXml;
using OfficeIMO.TestAssets;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using UglyToad.PdfPig;
using W = DocumentFormat.OpenXml.Wordprocessing;
using V = DocumentFormat.OpenXml.Vml;
using PdfCore = OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData("body", false)]
    [InlineData("body", true)]
    [InlineData("header", false)]
    [InlineData("header", true)]
    [InlineData("footer", false)]
    [InlineData("footer", true)]
    public void NativeFlowPreservesTextAroundPeerAndNestedBoxes(string scope, bool nested) {
        using WordDocument document = CreateJoinedParagraphDocument();
        WordHeaderFooter? story = scope == "body" ? null : scope == "header"
            ? document.PageSetup.Header : document.PageSetup.Footer;
        WordParagraph paragraph = story == null ? document.AddParagraph("PREFIX") : story.AddParagraph("PREFIX");
        WordParagraph first = paragraph.AddTextBox("FIRSTBOX", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square }).Paragraphs.Single();
        if (nested) {
            first.AddTextBox("INNERBOX", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
            first.AddText("AFTERINNER");
        }
        WordParagraph suffix = paragraph.AddText("SUFFIX");
        suffix.AddTextBox("SECONDBOX", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
        paragraph.AddText("ENDTEXT");
        if (story != null) {
            // SECTIONPAGES deliberately selects full running-story flow even
            // when the mixed story cannot use plain numbered-story admission.
            story.AddParagraph().Edit(p => p.Append(new W.SimpleField(new W.Run(new W.Text("888"))) { Instruction = " SECTIONPAGES " }));
            paragraph.Edit(p => p.Append(new W.SimpleField(new W.Run(new W.Text("999"))) { Instruction = " PAGE " }));
            document.AddParagraph("BODY");
        }
        string before = paragraph.Xml().OuterXml;
        Assert.Empty(document.ValidateDocument());
        var result = document.ConvertToPdfWithEvidence(new WordPdfExportOptions { IncludePageNumbers = false });
        // Boxes without nesting keep their own frames; nested ones keep the bounded source-order flow.
        bool placed = !nested;
        Assert.Equal(!placed, result.Report.Warnings.Any(warning => warning.Code == "native-mixed-text-box-layout-approximated"));
        using var pdf = PdfDocument.Open(result.Value.ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        string visible = string.Concat(pdf.GetPage(1).Letters.Select(letter => letter.Value));
        string[] tokens = nested
            ? new[] { "PREFIX", "FIRSTBOX", "INNERBOX", "AFTERINNER", "SUFFIX", "SECONDBOX", "ENDTEXT" }
            : new[] { "PREFIX", "FIRSTBOX", "SUFFIX", "SECONDBOX", "ENDTEXT" };
        int previous = -1;
        foreach (string token in tokens) {
            int position = visible.IndexOf(token, StringComparison.Ordinal);
            Assert.True(placed ? position >= 0 : position > previous, $"Missing or reordered {token}: {visible}");
            Assert.Equal(1, visible.Split(new[] { token }, StringSplitOptions.None).Length - 1);
            previous = position;
        }
        if (story != null) {
            Assert.DoesNotContain("888", visible); Assert.DoesNotContain("999", visible);
            Assert.Equal(2, visible.Count(character => character == '1'));
        }
        Assert.Equal(before, paragraph.Xml().OuterXml);
    }

    [Theory]
    [InlineData("body")]
    [InlineData("header")]
    [InlineData("footer")]
    public void NativeMixedTextBoxFlowRetainsSiblingInlinePictures(string scope) {
        using WordDocument document = CreateJoinedParagraphDocument();
        WordHeaderFooter? story = scope == "body" ? null : scope == "header"
            ? document.PageSetup.Header : document.PageSetup.Footer;
        WordParagraph paragraph = story == null ? document.AddParagraph("PREFIX") : story.AddParagraph("PREFIX");
        paragraph.AddTextBox("BOX", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
        using var image = new MemoryStream(OfficeIMO.Tests.Pdf.PdfPngTestImages.CreateRgbPng(2, 1));
        paragraph.AddImage(image, OfficeIMO.OfficeLength.Pixels(16D), OfficeIMO.OfficeLength.Pixels(32D), new OfficeIMO.Word.WordImageOptions { FileName = "inline.png" });
        paragraph.AddText("SUFFIX");
        if (story != null) {
            story.AddParagraph().AddField(WordFieldType.SectionPages);
            document.AddParagraph("BODY");
        }
        Assert.Empty(document.ValidateDocument());
        using var pdf = PdfDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.Single(pdf.GetPages().SelectMany(page => page.GetImages()));
        Assert.Contains("PREFIX", pdf.GetPage(1).Text); Assert.Contains("SUFFIX", pdf.GetPage(1).Text);
    }

    [Theory]
    [InlineData("body")]
    [InlineData("nested")]
    [InlineData("header")]
    [InlineData("footer")]
    public void NativeCellTextBoxesStandAtTheirAnchorWithoutAWarning(string scope) {
        using WordDocument document = CreateCellTextBoxDiagnosticControl(scope, includeBox: true, hidden: false, out _);
        var result = document.ConvertToPdfWithEvidence(CellTextBoxDiagnosticOptions());
        Assert.DoesNotContain(result.Report.Warnings, item => item.LossKind != OfficeIMO.OfficeConversionLossKind.None);
        using var pdf = PdfDocument.Open(result.ToBytes());
        Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text.Contains("BOX", StringComparison.Ordinal));
    }

    [Theory]
    [InlineData("header")]
    [InlineData("footer")]
    public void NativeCellTextBoxesReportFlattenedLayoutBeforeDeferredPaint(string scope) {
        using WordDocument document = CreateCellTextBoxDiagnosticControl(scope, includeBox: true, hidden: false,
            out WordParagraph cell);
        // Turned text is not placed at the anchor.
        cell.Edit(p => p.Descendants<DocumentFormat.OpenXml.Office2010.Word.DrawingShape.TextBodyProperties>().Single().Vertical =
            DocumentFormat.OpenXml.Drawing.TextVerticalValues.Vertical270);
        string sourceXml = cell.Xml().OuterXml;
        var result = document.ConvertToPdfWithEvidence(CellTextBoxDiagnosticOptions());
        var warning = Assert.Single(result.Report.Warnings,
            item => item.Code == "native-mixed-text-box-layout-approximated");
        Assert.Equal(OfficeIMO.OfficeConversionLossKind.Approximation, warning.LossKind);
        Assert.True(result.HasLoss);
        // Running-story paint is deferred until ToBytes; the report must be truthful already.
        Assert.ThrowsAny<OfficeConversionException>(() => result.ThrowIfLoss());
        Assert.ThrowsAny<OfficeConversionException>(() => result.Report.ThrowIfLoss());
        using var pdf = PdfDocument.Open(result.ToBytes());
        string visible = string.Concat(pdf.GetPages().SelectMany(page => page.Letters).Select(letter => letter.Value));
        int previous = -1;
        foreach (string token in new[] { "PREFIX", "BOX", "SUFFIX" }) {
            int position = visible.IndexOf(token, StringComparison.Ordinal);
            Assert.True(position > previous, $"Missing or reordered {token}: {visible}");
            Assert.Equal(1, visible.Split(new[] { token }, StringSplitOptions.None).Length - 1);
            previous = position;
        }
        Assert.DoesNotContain("FALLBACK", visible, StringComparison.Ordinal);
        Assert.Single(result.Report.Warnings, item => item.Code == warning.Code);
        Assert.Equal(sourceXml, cell.Xml().OuterXml);
    }

    [Theory]
    [InlineData("body", false)]
    [InlineData("body", true)]
    [InlineData("header", true)]
    public void NativeCellTextBoxWarningsIgnorePlainCellsAndHiddenHostingRuns(string scope, bool hiddenBox) {
        using WordDocument document = CreateCellTextBoxDiagnosticControl(scope,
            includeBox: hiddenBox, hidden: hiddenBox, out WordParagraph cell);
        string sourceXml = cell.Xml().OuterXml;
        var result = document.ConvertToPdfWithEvidence(CellTextBoxDiagnosticOptions());
        Assert.DoesNotContain(result.Report.Warnings, item => item.Code == "native-mixed-text-box-layout-approximated");
        Assert.False(result.HasLoss);
        result.ThrowIfLoss();
        using var pdf = PdfDocument.Open(result.ToBytes());
        string visible = string.Concat(pdf.GetPages().SelectMany(page => page.Letters).Select(letter => letter.Value));
        Assert.Contains("PREFIXSUFFIX", visible, StringComparison.Ordinal);
        Assert.DoesNotContain("BOX", visible, StringComparison.Ordinal);
        Assert.DoesNotContain("FALLBACK", visible, StringComparison.Ordinal);
        Assert.Equal(sourceXml, cell.Xml().OuterXml);
    }

    private static WordDocument CreateCellTextBoxDiagnosticControl(string scope, bool includeBox, bool hidden,
        out WordParagraph cell) {
        WordDocument document = WordDocument.Create();
        document.Settings.FontFamily = ManagedTextShapingTestAssets.FamilyName;
        document.AddParagraph("BODY").FontFamily = ManagedTextShapingTestAssets.FamilyName;
        WordTable table = scope switch {
            "header" => document.PageSetup.Header.AddTable(1, 1, WordTableStyle.TableNormal),
            "footer" => document.PageSetup.Footer.AddTable(1, 1, WordTableStyle.TableNormal),
            _ => document.AddTable(1, 1, WordTableStyle.TableNormal)
        };
        if (scope == "nested")
            table = table.Rows[0].Cells[0].AddTable(1, 1, WordTableStyle.TableNormal, removePrecedingParagraph: true);
        cell = table.Rows[0].Cells[0].Paragraphs[0];
        cell.Text = "PREFIX";
        cell.FontFamily = ManagedTextShapingTestAssets.FamilyName;
        if (includeBox) {
            WordTextBox box = cell.AddTextBox("BOX", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
            box.Paragraphs.Single().FontFamily = ManagedTextShapingTestAssets.FamilyName;
            cell.Edit(p => {
                AlternateContent alternate = p.Descendants<DocumentFormat.OpenXml.Drawing.Wordprocessing.Anchor>().Single()
                    .Ancestors<AlternateContent>().Single();
                foreach (W.Break lineBreak in alternate.Descendants<W.TextBoxContent>().Single().Descendants<W.Break>().ToArray())
                    lineBreak.Remove();
                alternate.Append(new AlternateContentFallback(new W.Picture(new V.Shape(new V.TextBox(
                    new W.TextBoxContent(new W.Paragraph(new W.Run(new W.Text("FALLBACK")))))) {
                    Id = "CellBoxFallback", Type = "#_x0000_t202", Style = "width:96pt;height:36pt"
                })));
                alternate.Remove();
                var host = new W.Run(alternate);
                if (hidden) host.RunProperties = new W.RunProperties(new W.Vanish());
                p.Append(host);
            });
        }
        cell.AddText("SUFFIX").FontFamily = ManagedTextShapingTestAssets.FamilyName;
        return document;
    }

    private static WordPdfExportOptions CellTextBoxDiagnosticOptions() {
        var pdf = new PdfCore.PdfCreateOptions();
        pdf.RegisterNamedFontFamily(new PdfCore.PdfEmbeddedFontFamily(ManagedTextShapingTestAssets.FamilyName,
            ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(Enumerable.Range(32, 95).ToArray())));
        return new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = (pdf).With(configured => { configured.ResourcePolicy = PdfCore.PdfResourcePolicy.CreatePortableDeterministic(); })
        };
    }
}
