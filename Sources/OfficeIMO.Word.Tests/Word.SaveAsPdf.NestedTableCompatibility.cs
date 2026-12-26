using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void NestedTablesConvertToPdfUpToTheDepthLimit(bool inHeader) {
        using WordDocument supported = CreateNestedTables(48, inHeader);
        byte[]? pdf = null;
        Exception? failure = null;
        // Worker threads can start with a small stack.
        var thread = new Thread(() => {
            try {
                pdf = supported.ToPdf(new WordPdfExportOptions { LossPolicy = OfficeLossPolicy.Report })
                    .ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
            } catch (Exception exception) {
                failure = exception;
            }
        }, 512 * 1024);
        thread.Start();
        thread.Join();

        Assert.Null(failure);
        // Extracted text leaves out headers.
        if (!inHeader) Assert.Equal("X", OfficeIMO.Pdf.PdfDocument.Load(pdf!).ExtractText().Trim());

        using WordDocument deeper = CreateNestedTables(52, inHeader);
        Assert.Contains("48 levels", Assert.Throws<InvalidDataException>(() => deeper.ToPdf()).Message, StringComparison.Ordinal);

        static WordDocument CreateNestedTables(int levels, bool inHeader) {
            WordDocument document = WordDocument.Create();
            WordTable table = inHeader ? document.Sections[0].PageSetup.Header.AddTable(1, 1) : document.AddTable(1, 1);
            for (int level = 1; level < levels; level++) table = table.Rows[0].Cells[0].AddTable(1, 1);
            table.Rows[0].Cells[0].Paragraphs[0].AddText("X");
            return document;
        }
    }

    [Theory]
    [InlineData(false, (short)40)]
    [InlineData(false, (short)0)]
    [InlineData(true, (short)40)]
    public void SaveAsPdf_NestedTableUsesItsPhysicalCellFrameAcrossCompatibilityModes(bool percentage, short childMarginTwips) {
        var modern = MeasureNestedCompatibilityFrame(WordCompatibilityMode.Word2013, percentage, childMarginTwips);
        var legacy = MeasureNestedCompatibilityFrame(WordCompatibilityMode.Word2010, percentage, childMarginTwips);

        Assert.True(legacy.AnchorX < modern.AnchorX,
            "The outer body table must retain its own legacy text-margin placement.");
        Assert.Equal(modern.RelativeChildX, legacy.RelativeChildX, precision: 2);
        Assert.Equal(modern.ColumnDistance, legacy.ColumnDistance, precision: 2);
    }

    [Fact]
    public void SaveAsPdf_NestedPercentageFrameIncludesItsOwnSeparateBorderSpacing() {
        var percentage = MeasureNestedSeparateDeclaredFrame(percentage: true);
        var absolute = MeasureNestedSeparateDeclaredFrame(percentage: false);
        Assert.Equal(absolute.RelativeChildX, percentage.RelativeChildX, precision: 2);
        Assert.Equal(absolute.ColumnDistance, percentage.ColumnDistance, precision: 2);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_CompressedNestedFixedGridRetainsPhysicalCellMargins(bool separateBorders) {
        const short additionalMarginTwips = 40;
        const short initialMarginTwips = 40;
        // Start above the mandatory half-border inset so added source margins
        // are physical growth rather than a change in border-floor admission.
        double originalColumnDistance = MeasureCompressedNestedFixedColumnDistance(initialMarginTwips, separateBorders);
        double enlargedColumnDistance = MeasureCompressedNestedFixedColumnDistance((short)(initialMarginTwips + additionalMarginTwips), separateBorders);
        // Both authored column boxes grow by their two added margins, and the
        // declared table frame grows by exactly the same total. The text-space
        // compression is therefore unchanged; margins remain physical distances.
        double addedMarginsInFirstCell = 2D * additionalMarginTwips / 20D;
        Assert.Equal(addedMarginsInFirstCell, enlargedColumnDistance - originalColumnDistance, precision: 2);
    }

    private static double MeasureCompressedNestedFixedColumnDistance(short childMarginTwips, bool separateBorders) {
        using WordDocument document = WordDocument.Create();
        document.CompatibilitySettings.CompatibilityMode = WordCompatibilityMode.Word2013;
        WordTable outer = document.AddTable(1, 1, WordTableStyle.TableGrid);
        ConfigureNestedLayoutTable(outer, 6000, 6000);
        WordTableCell parent = outer.Rows[0].Cells[0];
        parent.PaddingLeft = parent.PaddingRight = global::OfficeIMO.OfficeLength.Points(9D);
        ConfigureNestedLayoutParagraph(parent.Paragraphs[0], "FRAMEANCHOR");
        WordTable inner = parent.AddTable(1, 2, WordTableStyle.TableGrid);
        ConfigureNestedLayoutTable(inner, 2000 + 4 * childMarginTwips,
            900 + 2 * childMarginTwips, 2100 + 2 * childMarginTwips);
        inner.Edit(t => t.TableProperties!.TableIndentation = new W.TableIndentation { Width = 0, Type = W.TableWidthUnitValues.Dxa });
        if (separateBorders)
            inner.Edit(t => t.TableProperties.TableCellSpacing = new W.TableCellSpacing { Width = "60", Type = W.TableWidthUnitValues.Dxa });
        foreach (WordTableCell cell in inner.Rows[0].Cells) cell.PaddingLeft = cell.PaddingRight = global::OfficeIMO.OfficeLength.Points((childMarginTwips) / 20D);
        ConfigureNestedLayoutParagraph(inner.Rows[0].Cells[0].Paragraphs[0], "X");
        ConfigureNestedLayoutParagraph(inner.Rows[0].Cells[1].Paragraphs[0], "Y");
        Assert.Empty(document.ValidateDocument());
        string SourceXml() => WordPartXml.Document(document).OuterXml + WordPartXml.Styles(document).OuterXml +
            WordPartXml.Settings(document)!.OuterXml;
        string original = SourceXml();
        PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PageSize = new OfficePageSize(OfficeIMO.OfficeLength.Points(400D),OfficeIMO.OfficeLength.Points(500D)),
            Margins = OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(30D)),
            PdfOptions = { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() }
        });
        using var pdf = PdfPigDocument.Open(result.ToBytes());
        var words = Assert.Single(pdf.GetPages()).GetWords().ToArray();
        Assert.Single(words, word => word.Text == "FRAMEANCHOR");
        var left = Assert.Single(words, word => word.Text == "X");
        var right = Assert.Single(words, word => word.Text == "Y");
        Assert.Equal(left.BoundingBox.Bottom, right.BoundingBox.Bottom, precision: 2);
        Assert.DoesNotContain(result.Warnings, warning => warning.Code == "native-nested-table-layout-approximated");
        Assert.Equal(original, SourceXml());
        return right.BoundingBox.Left - left.BoundingBox.Left;
    }

    [Theory]
    [InlineData(WordCompatibilityMode.Word2010)]
    [InlineData(WordCompatibilityMode.Word2013)]
    public void SaveAsPdf_NestedPercentageAutoFitRetainsConstrainedAuthoredCellPreferences(WordCompatibilityMode mode) {
        // The cells ask for 150 points in a table of 99. Both columns keep their longest word and share the rest by what
        // their preferences exceed it.
        Assert.InRange(MeasureNestedCappedAutoFitGrid(mode), 16.1D, 16.4D);
    }

    private static double MeasureNestedCappedAutoFitGrid(WordCompatibilityMode mode) {
        using WordDocument document = WordDocument.Create();
        document.CompatibilitySettings.CompatibilityMode = mode;
        WordTable outer = document.AddTable(1, 1, WordTableStyle.TableGrid);
        ConfigureNestedLayoutTable(outer, 4320, 4320);
        WordTableCell parent = outer.Rows[0].Cells[0];
        parent.PaddingLeft = parent.PaddingRight = global::OfficeIMO.OfficeLength.Points(9D);
        ConfigureNestedLayoutParagraph(parent.Paragraphs[0], "FRAMEANCHOR");
        WordTable inner = parent.AddTable(2, 2, WordTableStyle.TableGrid);
        ConfigureNestedLayoutTable(inner, 3000, 900, 2100);
        inner.Width = WordTableWidth.Percent((2500) / 50d);
        inner.LayoutMode = WordTableLayoutMode.AutoFit;
        inner.Edit(t => {
            t.TableProperties!.TableIndentation = new W.TableIndentation { Width = 0, Type = W.TableWidthUnitValues.Dxa };
            t.TableProperties.TableBorders = new W.TableBorders(
                new W.TopBorder { Val = W.BorderValues.Single, Size = 8U },
                new W.LeftBorder { Val = W.BorderValues.Single, Size = 8U },
                new W.BottomBorder { Val = W.BorderValues.Single, Size = 8U },
                new W.RightBorder { Val = W.BorderValues.Single, Size = 8U },
                new W.InsideHorizontalBorder { Val = W.BorderValues.Single, Size = 8U },
                new W.InsideVerticalBorder { Val = W.BorderValues.Single, Size = 8U });
        });
        foreach (WordTableRow row in inner.Rows)
            foreach (WordTableCell cell in row.Cells) cell.PaddingLeft = cell.PaddingRight = global::OfficeIMO.OfficeLength.Points(2D);
        ConfigureNestedLayoutParagraph(inner.Rows[0].Cells[0].Paragraphs[0], "X");
        ConfigureNestedLayoutParagraph(inner.Rows[1].Cells[0].Paragraphs[0], "Y");
        ConfigureNestedLayoutParagraph(inner.Rows[0].Cells[1].Paragraphs[0], "R1 A characteristically detailed description.");
        ConfigureNestedLayoutParagraph(inner.Rows[1].Cells[1].Paragraphs[0], "R2 A characteristically detailed description.");
        ConfigureNestedLayoutParagraph(document.AddParagraph(), "BODYAFTER");
        Assert.Empty(document.ValidateDocument());
        string SourceXml() => WordPartXml.Document(document).OuterXml + WordPartXml.Styles(document).OuterXml +
            WordPartXml.Settings(document)!.OuterXml;
        string original = SourceXml();
        PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PageSize = new OfficePageSize(OfficeIMO.OfficeLength.Points(400D),OfficeIMO.OfficeLength.Points(500D)),
            Margins = OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(30D)),
            PdfOptions = { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() }
        });
        using var pdf = PdfPigDocument.Open(result.ToBytes());
        var page = Assert.Single(pdf.GetPages());
        var words = page.GetWords().ToArray();
        var left = Assert.Single(words, word => word.Text == "X");
        var right = Assert.Single(words, word => word.Text == "R1");
        var letters = page.Letters.ToArray();
        Assert.Equal("FRAMEANCHORXR1Acharacteristicallydetaileddescription.YR2Acharacteristicallydetaileddescription.BODYAFTER",
            string.Concat(letters.Select(letter => letter.Value)).Replace(" ", ""));
        Assert.DoesNotContain(result.Warnings, warning => warning.Code == "native-nested-table-layout-approximated");
        Assert.Equal(original, SourceXml());
        return right.Letters[0].StartBaseLine.X - left.Letters[0].StartBaseLine.X;
    }

    private static (double RelativeChildX, double ColumnDistance) MeasureNestedSeparateDeclaredFrame(bool percentage) {
        const int parentWidthTwips = 6000;
        const short parentMarginTwips = 180;
        const uint borderSizeEighthsOfPoint = 8U;
        const int borderWidthTwips = 20;
        const int percentageFiftieths = 2500;
        // This absolute counterpart is derived from the same authored cell frame
        // and border, independently of the table's own separate-spacing envelope.
        int declaredWidthTwips = (parentWidthTwips - 2 * parentMarginTwips - borderWidthTwips) * percentageFiftieths / 5000;
        using WordDocument document = WordDocument.Create();
        document.CompatibilitySettings.CompatibilityMode = WordCompatibilityMode.Word2010;
        WordTable outer = document.AddTable(1, 1, WordTableStyle.TableGrid);
        ConfigureNestedLayoutTable(outer, parentWidthTwips, parentWidthTwips);
        WordTableCell parent = outer.Rows[0].Cells[0];
        parent.PaddingLeft = parent.PaddingRight = global::OfficeIMO.OfficeLength.Points((parentMarginTwips) / 20D);
        ConfigureNestedLayoutParagraph(parent.Paragraphs[0], "FRAMEANCHOR");
        WordTable inner = parent.AddTable(1, 2, WordTableStyle.TableGrid);
        ConfigureNestedLayoutTable(inner, declaredWidthTwips, 900, 2100);
        inner.Edit(t => {
            t.TableProperties!.TableIndentation = new W.TableIndentation { Width = 0, Type = W.TableWidthUnitValues.Dxa };
            t.TableProperties.TableCellSpacing = new W.TableCellSpacing { Width = "60", Type = W.TableWidthUnitValues.Dxa };
            t.TableProperties.TableBorders = new W.TableBorders(
                new W.TopBorder { Val = W.BorderValues.Single, Size = borderSizeEighthsOfPoint },
                new W.LeftBorder { Val = W.BorderValues.Single, Size = borderSizeEighthsOfPoint },
                new W.BottomBorder { Val = W.BorderValues.Single, Size = borderSizeEighthsOfPoint },
                new W.RightBorder { Val = W.BorderValues.Single, Size = borderSizeEighthsOfPoint },
                new W.InsideHorizontalBorder { Val = W.BorderValues.Single, Size = borderSizeEighthsOfPoint },
                new W.InsideVerticalBorder { Val = W.BorderValues.Single, Size = borderSizeEighthsOfPoint });
        });
        if (percentage) { inner.Width = WordTableWidth.Percent((percentageFiftieths) / 50d); }
        foreach (WordTableCell cell in inner.Rows[0].Cells) cell.PaddingLeft = cell.PaddingRight = global::OfficeIMO.OfficeLength.Points(2D);
        ConfigureNestedLayoutParagraph(inner.Rows[0].Cells[0].Paragraphs[0], "LEFT");
        ConfigureNestedLayoutParagraph(inner.Rows[0].Cells[1].Paragraphs[0], "RIGHT");
        Assert.Empty(document.ValidateDocument());
        string SourceXml() => WordPartXml.Document(document).OuterXml + WordPartXml.Styles(document).OuterXml +
            WordPartXml.Settings(document)!.OuterXml;
        string original = SourceXml();
        PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PageSize = new OfficePageSize(OfficeIMO.OfficeLength.Points(400D),OfficeIMO.OfficeLength.Points(500D)),
            Margins = OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(30D)),
            PdfOptions = { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() }
        });
        using var pdf = PdfPigDocument.Open(result.ToBytes());
        var words = Assert.Single(pdf.GetPages()).GetWords().ToArray();
        var anchor = Assert.Single(words, word => word.Text == "FRAMEANCHOR");
        var left = Assert.Single(words, word => word.Text == "LEFT");
        var right = Assert.Single(words, word => word.Text == "RIGHT");
        Assert.DoesNotContain(result.Warnings, warning => warning.Code == "native-nested-table-layout-approximated");
        Assert.Equal(original, SourceXml());
        return (left.BoundingBox.Left - anchor.BoundingBox.Left, right.BoundingBox.Left - left.BoundingBox.Left);
    }

    private static (double AnchorX, double RelativeChildX, double ColumnDistance) MeasureNestedCompatibilityFrame(
        WordCompatibilityMode mode, bool percentage, short childMarginTwips) {
        using WordDocument document = WordDocument.Create();
        document.CompatibilitySettings.CompatibilityMode = mode;
        WordTable outer = document.AddTable(1, 1, WordTableStyle.TableGrid);
        ConfigureNestedLayoutTable(outer, 6000, 6000);
        WordTableCell parent = outer.Rows[0].Cells[0];
        parent.PaddingLeft = parent.PaddingRight = global::OfficeIMO.OfficeLength.Points(9D);
        ConfigureNestedLayoutParagraph(parent.Paragraphs[0], "FRAMEANCHOR");
        WordTable inner = parent.AddTable(1, 2, WordTableStyle.TableGrid);
        ConfigureNestedLayoutTable(inner, 3000, 900, 2100);
        inner.Edit(t => t.TableProperties!.TableIndentation = new W.TableIndentation { Width = 0, Type = W.TableWidthUnitValues.Dxa });
        if (percentage) {
            inner.Width = WordTableWidth.Percent((2500) / 50d);
        }
        foreach (WordTableCell cell in inner.Rows[0].Cells)
            cell.PaddingLeft = cell.PaddingRight = global::OfficeIMO.OfficeLength.Points((childMarginTwips) / 20D);
        ConfigureNestedLayoutParagraph(inner.Rows[0].Cells[0].Paragraphs[0], "LEFT");
        ConfigureNestedLayoutParagraph(inner.Rows[0].Cells[1].Paragraphs[0], "RIGHT");
        Assert.Empty(document.ValidateDocument());
        string SourceXml() => WordPartXml.Document(document).OuterXml + WordPartXml.StylesOrNull(document)?.OuterXml +
            WordPartXml.Settings(document)?.OuterXml;
        string original = SourceXml();
        PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PageSize = new OfficePageSize(OfficeIMO.OfficeLength.Points(400D),OfficeIMO.OfficeLength.Points(500D)),
            Margins = OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(30D)),
            PdfOptions = { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() }
        });
        using var pdf = PdfPigDocument.Open(result.ToBytes());
        var words = Assert.Single(pdf.GetPages()).GetWords().ToArray();
        var anchor = Assert.Single(words, word => word.Text == "FRAMEANCHOR");
        var left = Assert.Single(words, word => word.Text == "LEFT");
        var right = Assert.Single(words, word => word.Text == "RIGHT");
        Assert.Equal(left.BoundingBox.Bottom, right.BoundingBox.Bottom, precision: 2);
        Assert.DoesNotContain(result.Warnings, warning => warning.Code == "native-nested-table-layout-approximated");
        Assert.Equal(original, SourceXml());
        return (anchor.BoundingBox.Left, left.BoundingBox.Left - anchor.BoundingBox.Left,
            right.BoundingBox.Left - left.BoundingBox.Left);
    }
}
