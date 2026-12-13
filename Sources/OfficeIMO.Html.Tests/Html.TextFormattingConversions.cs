using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Html;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using OfficeIMO.OneNote;
using OfficeIMO.OneNote.Html;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Html;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using OfficeIMO.Word.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public class HtmlTextFormattingConversionTests {
    [Fact]
    public void ManagedHtmlRenderingComposesNestedScriptsAndSmallCapsAfterTextTransform() {
        const string html = """
            <p><sup><strong>Nested</strong></sup>
            <span style="font-variant:small-caps;text-transform:lowercase">MiXeD</span></p>
            """;

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(
            HtmlConversionDocument.Parse(html),
            new HtmlRenderOptions());
        HtmlRenderPage page = Assert.Single(rendered.Pages);
        HtmlRenderText nested = Assert.Single(page.Visuals.OfType<HtmlRenderText>(), item => item.Text == "Nested");
        HtmlRenderText smallCaps = Assert.Single(page.Visuals.OfType<HtmlRenderText>(), item => item.Text == "MIXED");

        Assert.Equal(OfficeTextBaseline.Superscript, nested.Baseline);
        Assert.True((nested.Font.Style & OfficeFontStyle.Bold) == OfficeFontStyle.Bold);
        Assert.Equal("MIXED", smallCaps.Text);
    }

    [Fact]
    public void ManagedHtmlRenderingKeepsParentScriptShiftForBaselineAlignedDescendants() {
        const string html = "<p><sup><span style=\"vertical-align:baseline\">Raised</span></sup><sub><span style=\"vertical-align:baseline\">Lowered</span></sub></p>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(
            HtmlConversionDocument.Parse(html),
            new HtmlRenderOptions());
        HtmlRenderPage page = Assert.Single(rendered.Pages);
        HtmlRenderText raised = Assert.Single(page.Visuals.OfType<HtmlRenderText>(), item => item.Text == "Raised");
        HtmlRenderText lowered = Assert.Single(page.Visuals.OfType<HtmlRenderText>(), item => item.Text == "Lowered");

        Assert.Equal(OfficeTextBaseline.Superscript, raised.Baseline);
        Assert.Equal(OfficeTextBaseline.Subscript, lowered.Baseline);
    }

    [Fact]
    public void ManagedHtmlRenderingComposesOpposingNestedScriptShifts() {
        const string html = "<p><sup><sub>First</sub></sup><sub><sup>Second</sup></sub><sup><sup>Raised</sup></sup><sub><sub>Lowered</sub></sub></p>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(
            HtmlConversionDocument.Parse(html),
            new HtmlRenderOptions());
        HtmlRenderText[] text = Assert.Single(rendered.Pages).Visuals.OfType<HtmlRenderText>()
            .Where(item => item.Text.Length > 0)
            .ToArray();

        HtmlRenderText first = Assert.Single(text, item => item.Text == "First");
        HtmlRenderText second = Assert.Single(text, item => item.Text == "Second");
        HtmlRenderText raised = Assert.Single(text, item => item.Text == "Raised");
        HtmlRenderText lowered = Assert.Single(text, item => item.Text == "Lowered");
        Assert.Equal(OfficeTextBaseline.Superscript, first.Baseline);
        Assert.Equal(1, first.BaselineLevel);
        Assert.Equal(OfficeTextBaseline.Superscript, second.Baseline);
        Assert.Equal(1, second.BaselineLevel);
        Assert.Equal(16D / 1.2D / 1.2D, first.Font.Size, 6);
        Assert.Equal(16D / 1.2D / 1.2D, second.Font.Size, 6);
        Assert.Equal(1D, first.BaselineScale);
        Assert.Equal(1D, second.BaselineScale);
        Assert.True(first.BaselineOffset < 0D);
        Assert.True(second.BaselineOffset < 0D);
        Assert.Equal(OfficeTextBaseline.Superscript, raised.Baseline);
        Assert.Equal(2, raised.BaselineLevel);
        Assert.Equal(OfficeTextBaseline.Subscript, lowered.Baseline);
        Assert.Equal(-2, lowered.BaselineLevel);

        OfficeDrawing drawing = Assert.Single(rendered.Pages).CreateDrawing();
        Assert.Equal(2, Assert.Single(drawing.Elements.OfType<OfficeDrawingText>(), item => item.Text == "Raised").BaselineLevel);
        Assert.Equal(-2, Assert.Single(drawing.Elements.OfType<OfficeDrawingText>(), item => item.Text == "Lowered").BaselineLevel);

        OfficeTextScriptGeometry single = OfficeTextScriptGeometry.Resolve(20D, 1);
        OfficeTextScriptGeometry nested = OfficeTextScriptGeometry.Resolve(20D, 2);
        Assert.Equal(13D, single.RenderedFontSize, 6);
        Assert.Equal(8.45D, nested.RenderedFontSize, 6);
        Assert.True(nested.BaselineOffset < single.BaselineOffset);

        string svg = Encoding.UTF8.GetString(HtmlConversionDocument.Parse(html).ToImage(new HtmlRenderOptions { Format = OfficeImageExportFormat.Svg }).Bytes);
        Assert.Contains("Raised", SvgPaintedText.Read(svg), StringComparison.Ordinal);
        Assert.Contains("Lowered", SvgPaintedText.Read(svg), StringComparison.Ordinal);
    }

    [Fact]
    public void ManagedHtmlRenderingPreservesNumericVerticalAlignOffsets() {
        const string html = "<p><span style=\"vertical-align:5px\">Pixels</span><span style=\"vertical-align:50%\">Percent</span></p>";

        HtmlRenderText[] text = Assert.Single(HtmlRenderTestDriver.Render(
                HtmlConversionDocument.Parse(html), new HtmlRenderOptions()).Pages)
            .Visuals.OfType<HtmlRenderText>().Where(item => item.Text.Length > 0).ToArray();
        HtmlRenderText pixels = Assert.Single(text, item => item.Text == "Pixels");
        HtmlRenderText percent = Assert.Single(text, item => item.Text == "Percent");

        Assert.Equal(1D, pixels.BaselineScale, 6);
        Assert.Equal(-5D, pixels.BaselineOffset, 6);
        Assert.True(percent.BaselineOffset < pixels.BaselineOffset);
        OfficeDrawing drawing = Assert.Single(HtmlRenderTestDriver.Render(
                HtmlConversionDocument.Parse(html), new HtmlRenderOptions()).Pages).CreateDrawing();
        Assert.Equal(-5D, Assert.Single(drawing.Elements.OfType<OfficeDrawingText>(), item => item.Text == "Pixels").BaselineOffset, 6);
    }

    [Fact]
    public void ManagedHtmlRenderingRecognizesInheritedFontVariantCapsLonghand() {
        const string html = "<p style=\"font-variant-caps:small-caps\"><span>Longhand</span></p>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(
            HtmlConversionDocument.Parse(html),
            new HtmlRenderOptions());
        HtmlRenderText[] text = Assert.Single(rendered.Pages).Visuals.OfType<HtmlRenderText>()
            .Where(item => item.Text.Length > 0).ToArray();

        Assert.Equal("LONGHAND", string.Concat(text.Select(item => item.Text)));
        Assert.True(Assert.Single(text, item => item.Text == "ONGHAND").Font.Size < Assert.Single(text, item => item.Text == "L").Font.Size);
        Assert.Contains(rendered.NativeDiagnostics, diagnostic =>
            diagnostic.Code == HtmlRenderDiagnosticCodes.FontVariantApproximated
            && diagnostic.Detail.Contains("font-variant-caps=small-caps", StringComparison.Ordinal));
    }

    [Fact]
    public void ManagedHtmlRenderingUsesInheritedLanguageForCapsAndTextTransforms() {
        const string html = "<p lang=\"tr\"><span style=\"font-variant-caps:small-caps\">i</span><span style=\"text-transform:uppercase\">i</span></p>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(
            HtmlConversionDocument.Parse(html),
            new HtmlRenderOptions());
        HtmlRenderText[] text = Assert.Single(rendered.Pages).Visuals.OfType<HtmlRenderText>()
            .Where(item => item.Text.Length > 0)
            .ToArray();

        Assert.Equal(2, text.Length);
        Assert.All(text, item => Assert.Equal("İ", item.Text));
    }

    [Fact]
    public void ManagedHtmlRenderingPreservesDecorationPatternsAndScriptsAcrossDrawingSvgAndRasterFormats() {
        const string html = """
            <p style="font-family:'Aptos';font-size:20px;color:#336699;font-weight:700;font-style:italic">
              <span style="text-decoration-line:underline line-through;text-decoration-style:wavy">Styled</span>
              <sup style="text-decoration-line:underline;text-decoration-style:double">Super</sup>
              <sub style="text-decoration-line:line-through;text-decoration-style:dotted">Sub</sub>
              <span style="font-variant:small-caps">SmallCaps</span>
            </p>
            """;
        HtmlConversionDocument document = HtmlConversionDocument.Parse(html);
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(document, new HtmlRenderOptions());
        HtmlRenderPage page = Assert.Single(rendered.Pages);
        HtmlRenderText styled = Assert.Single(page.Visuals.OfType<HtmlRenderText>(), item => item.Text == "Styled");
        HtmlRenderText superscript = Assert.Single(page.Visuals.OfType<HtmlRenderText>(), item => item.Text == "Super");
        HtmlRenderText subscript = Assert.Single(page.Visuals.OfType<HtmlRenderText>(), item => item.Text == "Sub");
        // Synthetic small caps: capitals keep their size, lowercase letters become smaller capitals.
        HtmlRenderText[] visibleTexts = page.Visuals.OfType<HtmlRenderText>().Where(item => item.Text.Trim().Length > 0).ToArray();

        Assert.Equal(OfficeTextDecorationStyle.Wavy, styled.UnderlineStyle);
        Assert.Equal(OfficeTextDecorationStyle.Wavy, styled.StrikethroughStyle);
        Assert.Equal(OfficeTextBaseline.Superscript, superscript.Baseline);
        Assert.Equal(OfficeTextDecorationStyle.Double, superscript.UnderlineStyle);
        Assert.Equal(OfficeTextBaseline.Subscript, subscript.Baseline);
        Assert.Equal(OfficeTextDecorationStyle.Dotted, subscript.StrikethroughStyle);
        Assert.Contains("SMALLCAPS", string.Concat(visibleTexts.Select(item => item.Text.Trim())));
        Assert.True(Assert.Single(visibleTexts, item => item.Text.Trim() == "MALL").Font.Size
            < Assert.Single(visibleTexts, item => item.Text.Trim() == "S").Font.Size);
        Assert.Contains(rendered.Diagnostics, diagnostic =>
            diagnostic.Code == HtmlRenderDiagnosticCodes.FontVariantApproximated
            && diagnostic.LossKind == OfficeConversionLossKind.Approximation);

        OfficeDrawing drawing = page.CreateDrawing();
        OfficeDrawingText drawingSuper = Assert.Single(drawing.Elements.OfType<OfficeDrawingText>(), item => item.Text == "Super");
        Assert.Equal(OfficeTextBaseline.Superscript, drawingSuper.Baseline);
        Assert.Equal(OfficeTextDecorationStyle.Double, drawingSuper.UnderlineStyle);

        byte[] svgBytes = document.ToImage(new HtmlRenderOptions { Format = OfficeImageExportFormat.Svg }).Bytes;
        OfficeDrawing svgDrawing = HtmlSvgPaintAssertions.Read(svgBytes);
        HtmlSvgPaintAssertions.WavyStrokes(svgDrawing, OfficeColor.FromRgb(0x33, 0x66, 0x99), 2);
        HtmlSvgPaintAssertions.DoubleStroke(svgDrawing, OfficeColor.FromRgb(0x33, 0x66, 0x99));
        HtmlSvgPaintAssertions.TextPaint(svgDrawing, svgBytes, "Styled");

        foreach (OfficeImageExportFormat format in new[] {
                     OfficeImageExportFormat.Png,
                     OfficeImageExportFormat.Jpeg,
                     OfficeImageExportFormat.Tiff,
                     OfficeImageExportFormat.Webp
                 }) {
            OfficeImageExportResult image = document.ToImage(new HtmlRenderOptions { Format = format });
            Assert.Equal(format, image.Format);
            Assert.True(image.Bytes.Length > 32);
        }
    }

    [Fact]
    public void WordHtmlRoundTripRetainsNativeUnderlineDoubleStrikeBaselineCapsAndFontProperties() {
        using WordDocument source = WordDocument.Create();
        WordParagraph authored = source.AddParagraph("Styled");
        authored.Bold().Italic().Underline(WordUnderlineStyle.WavyDouble)
            .DoubleStrikethrough().Superscript().SmallCaps()
            .FontFamily("Aptos").FontSize(global::OfficeIMO.OfficeLength.Points(14)).Color(OfficeColor.Parse("336699"));

        HtmlTextConversionResult export = source.ConvertToHtmlWithEvidence(new WordHtmlExportOptions { IncludeFontStyles = true });
        Assert.Contains("data-officeimo-word-underline=\"WavyDouble\"", export.Value, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-word-double-strike=\"true\"", export.Value, StringComparison.Ordinal);
        Assert.Contains("<sup", export.Value, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("font-variant:small-caps", export.Value, StringComparison.OrdinalIgnoreCase);

        using WordDocument imported = HtmlConversionDocument
            .Parse(export.Value, HtmlConversionDocumentOptions.CreateTrustedProfile())
            .ConvertToWordWithEvidence()
            .RequireValue();
        WordParagraph actual = Assert.Single(imported.Paragraphs);
        Assert.True(actual.Bold);
        Assert.True(actual.Italic);
        Assert.Equal(WordUnderlineStyle.WavyDouble, actual.Underline);
        Assert.True(actual.DoubleStrikethrough);
        Assert.Equal(WordVerticalTextPosition.Superscript, actual.VerticalTextAlignment);
        Assert.Equal(WordCapsStyle.SmallCaps, actual.CapsStyle);
        Assert.Equal("Aptos", actual.FontFamily);
        Assert.Equal(OfficeColor.Parse("336699"), actual.Color);
    }

    [Fact]
    public void ExcelSemanticHtmlRoundTripRetainsCellAndRichRunTypography() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Text");
        sheet.Cell(1, 1).Value("Cell").Bold().Italic()
            .Underline(ExcelUnderlineStyle.DoubleAccounting).Strikethrough()
            .Superscript().FontFamily("Aptos").FontSize(global::OfficeIMO.OfficeLength.Points(14)).Color(global::OfficeIMO.OfficeColor.Parse("336699"));
        sheet.Cell(2, 1).RichText(
            new ExcelRichTextRun("Rich") {
                Bold = true,
                Underline = true,
                UnderlineStyle = ExcelUnderlineStyle.SingleAccounting,
                FontFamily = "Aptos",
                FontSize = global::OfficeIMO.OfficeLength.Points(13),
                Color = global::OfficeIMO.OfficeColor.Parse("663399")
            },
            new ExcelRichTextRun("Sub") {
                Italic = true,
                Strikethrough = true,
                VerticalTextAlignment = ExcelVerticalTextAlignment.Subscript
            });

        string html = source.ToHtml(ExcelHtmlExportOptions.CreateSemanticTablesProfile());
        Assert.Contains("data-officeimo-excel-underline=\"DoubleAccounting\"", html, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-excel-underline=\"SingleAccounting\"", html, StringComparison.Ordinal);
        Assert.Contains("text-decoration-line:underline;text-decoration-style:double", html, StringComparison.Ordinal);
        Assert.Contains("text-decoration-line:line-through;text-decoration-style:solid", html, StringComparison.Ordinal);

        using ExcelDocument imported = HtmlConversionDocument
            .Parse(html, HtmlConversionDocumentOptions.CreateTrustedProfile())
            .ConvertToExcelWithEvidence()
            .RequireValue();
        ExcelSheet actualSheet = Assert.Single(imported.Sheets);
        ExcelCellStyleInfo cellStyle = actualSheet.Cell(1, 1).GetStyle();
        Assert.True(cellStyle.Bold);
        Assert.True(cellStyle.Italic);
        Assert.Equal(ExcelUnderlineStyle.DoubleAccounting, cellStyle.UnderlineStyle);
        Assert.True(cellStyle.Strikethrough);
        Assert.Equal(ExcelVerticalTextAlignment.Superscript, cellStyle.VerticalTextAlignment);
        Assert.Equal("Aptos", cellStyle.FontName);
        Assert.Equal(14D, cellStyle.FontSize?.ToPoints());
        Assert.Equal("336699", cellStyle.FontColorHex);

        ExcelRichTextRun[] runs = actualSheet.Cell(2, 1).GetRichText().ToArray();
        Assert.Equal(2, runs.Length);
        Assert.Equal(ExcelUnderlineStyle.SingleAccounting, runs[0].UnderlineStyle);
        Assert.Equal("Aptos", runs[0].FontFamily);
        Assert.Equal(global::OfficeIMO.OfficeLength.Points(13D), runs[0].FontSize);
        Assert.Equal(ExcelVerticalTextAlignment.Subscript, runs[1].VerticalTextAlignment);
        Assert.True(runs[1].Strikethrough);
    }

    [Fact]
    public void ExcelSemanticHtmlRoundTripRetainsTypographyOnEmptyTemplateCells() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Template");
        sheet.Cell(1, 1).Value("Anchor");
        sheet.Cell(1, 2).Bold().Italic()
            .Underline(ExcelUnderlineStyle.DoubleAccounting).Strikethrough()
            .Subscript().FontFamily("Aptos").FontSize(global::OfficeIMO.OfficeLength.Points(14)).Color(global::OfficeIMO.OfficeColor.Parse("336699"));

        string html = source.ToHtml(ExcelHtmlExportOptions.CreateSemanticTablesProfile());
        Assert.Contains("data-officeimo-empty=\"true\"", html, StringComparison.Ordinal);

        using ExcelDocument imported = HtmlConversionDocument
            .Parse(html, HtmlConversionDocumentOptions.CreateTrustedProfile())
            .ConvertToExcelWithEvidence()
            .RequireValue();
        ExcelSheet actualSheet = Assert.Single(imported.Sheets);
        ExcelCellStyleInfo style = actualSheet.Cell(1, 2).GetStyle();

        Assert.False(actualSheet.TryGetCellValueSnapshot(1, 2, out _));
        Assert.True(style.Bold);
        Assert.True(style.Italic);
        Assert.Equal(ExcelUnderlineStyle.DoubleAccounting, style.UnderlineStyle);
        Assert.True(style.Strikethrough);
        Assert.Equal(ExcelVerticalTextAlignment.Subscript, style.VerticalTextAlignment);
        Assert.Equal("Aptos", style.FontName);
        Assert.Equal(14D, style.FontSize?.ToPoints());
        Assert.Equal("336699", style.FontColorHex);
    }

    [Fact]
    public void ExcelHtmlImportTreatsEightDigitCssColorsAsRgba() {
        const string html = "<section class=\"officeimo-sheet\" data-officeimo-sheet=\"Alpha\"><table><tr><td style=\"color:#33669980\"><span style=\"color:#CC330040\">Alpha</span></td></tr></table></section>";

        using ExcelDocument imported = HtmlConversionDocument
            .Parse(html, HtmlConversionDocumentOptions.CreateTrustedProfile())
            .ConvertToExcelWithEvidence()
            .RequireValue();
        ExcelSheet sheet = Assert.Single(imported.Sheets);

        Assert.Equal("336699", sheet.Cell(1, 1).GetStyle().FontColorHex);
        Assert.Equal("40CC3300", Assert.Single(sheet.Cell(1, 1).GetRichText()).Color?.ToArgbHex());

        using ExcelDocument generic = HtmlConversionDocument
            .Parse("<table><tr><td style=\"color:#11223380\">Generic</td></tr></table>")
            .ConvertToExcelWithEvidence(new HtmlExcelExportOptions { Mode = HtmlImportMode.Generic })
            .RequireValue();
        Assert.Equal("112233", Assert.Single(generic.Sheets).Cell(1, 1).GetStyle().FontColorHex);
    }

    [Fact]
    public void ExcelHtmlImportWalksPlainAndNestedStyledTextInDomOrder() {
        using ExcelDocument source = ExcelDocument.Create();
        source.AddSheet("Text").Cell(1, 1).Value("Placeholder");
        ExcelHtmlExportOptions options = ExcelHtmlExportOptions.CreateSemanticTablesProfile();
        options.HeaderMode = ExcelHtmlHeaderMode.None;
        string html = source.ToHtml(options)
            .Replace("data-officeimo-value=\"Placeholder\"", "data-officeimo-value=\"plain bold nested tail\"")
            .Replace(">Placeholder</td>",
                ">plain <span style=\"font-weight:700\">bold <span style=\"font-style:italic\">nested</span></span> tail</td>");
        Assert.DoesNotContain(">Placeholder</td>", html, StringComparison.Ordinal);
        Assert.Contains(">plain <span", html, StringComparison.Ordinal);

        using ExcelDocument imported = HtmlConversionDocument
            .Parse(html, HtmlConversionDocumentOptions.CreateTrustedProfile())
            .ConvertToExcelWithEvidence()
            .RequireValue();
        ExcelSheet importedSheet = Assert.Single(imported.Sheets);
        ExcelRichTextRun[] runs = importedSheet.Cell(1, 1).GetRichText().ToArray();

        Assert.Equal("plain bold nested tail", string.Concat(runs.Select(run => run.Text)));
        Assert.Contains(runs, run => run.Text == "plain " && !run.Bold && !run.Italic);
        Assert.Contains(runs, run => run.Text == "bold " && run.Bold && !run.Italic);
        Assert.Contains(runs, run => run.Text == "nested" && run.Bold && run.Italic);
        Assert.Contains(runs, run => run.Text == " tail" && !run.Bold && !run.Italic);
    }

    [Fact]
    public void ExcelHtmlImportPreservesBreaksBetweenRichTextRuns() {
        const string html = "<table><tr><td><span style=\"font-weight:700\">one</span><br><span style=\"font-style:italic\">two</span></td></tr></table>";

        using ExcelDocument imported = HtmlConversionDocument
            .Parse(html)
            .ConvertToExcelWithEvidence(new HtmlExcelExportOptions { Mode = HtmlImportMode.Generic })
            .RequireValue();
        ExcelSheet sheet = Assert.Single(imported.Sheets);
        ExcelRichTextRun[] runs = sheet.Cell(1, 1).GetRichText().ToArray();

        Assert.Equal("one\ntwo", string.Concat(runs.Select(run => run.Text)));
        Assert.Contains(runs, run => run.Text == "one" && run.Bold);
        Assert.Contains(runs, run => run.Text == "\n");
        Assert.Contains(runs, run => run.Text == "two" && run.Italic);
        Assert.True(sheet.TryGetCellValueSnapshot(1, 1, out ExcelNativeCellValueInfo? snapshot));
        Assert.Equal("one\ntwo", snapshot!.Text);
    }

    [Fact]
    public void ExcelSemanticHtmlRoundTripAppliesCellTypographyToRichRuns() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelCell cell = source.AddSheet("Text").Cell(1, 1)
            .RichText(
                new ExcelRichTextRun("Inherited"),
                new ExcelRichTextRun(" Override") { Italic = true, Color = global::OfficeIMO.OfficeColor.Parse("CC0000") })
            .Bold()
            .Underline(ExcelUnderlineStyle.Double)
            .Strikethrough()
            .Superscript()
            .FontFamily("Aptos")
            .FontSize(global::OfficeIMO.OfficeLength.Points(15))
            .Color(global::OfficeIMO.OfficeColor.Parse("336699"));

        string html = source.ToHtml(ExcelHtmlExportOptions.CreateSemanticTablesProfile());
        using ExcelDocument imported = HtmlConversionDocument
            .Parse(html, HtmlConversionDocumentOptions.CreateTrustedProfile())
            .ConvertToExcelWithEvidence()
            .RequireValue();

        ExcelRichTextRun[] runs = imported.Sheets.Single().Cell(1, 1).GetRichText().ToArray();
        Assert.Equal(2, runs.Length);
        Assert.All(runs, run => {
            Assert.True(run.Bold);
            Assert.Equal(ExcelUnderlineStyle.Double, run.UnderlineStyle);
            Assert.True(run.Strikethrough);
            Assert.Equal(ExcelVerticalTextAlignment.Superscript, run.VerticalTextAlignment);
            Assert.Equal("Aptos", run.FontFamily);
            Assert.Equal(global::OfficeIMO.OfficeLength.Points(15D), run.FontSize);
        });
        Assert.Equal("FF336699", runs[0].Color?.ToArgbHex());
        Assert.Equal("FFCC0000", runs[1].Color?.ToArgbHex());
        Assert.True(runs[1].Italic);
    }

    [Fact]
    public void ExcelSemanticHtmlPreservesDirectStyleResetsAndRendersPlainCellScriptsInline() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Text");
        sheet.Cell(1, 1)
            .RichText(new ExcelRichTextRun("Direct off") {
                Bold = false,
                Italic = false,
                Underline = false,
                Strikethrough = false,
                VerticalTextAlignment = ExcelVerticalTextAlignment.Baseline
            })
            .Bold().Italic().Underline().Strikethrough().Superscript();
        sheet.Cell(2, 1).Value("Plain script").Subscript();

        string html = source.ToHtml(ExcelHtmlExportOptions.CreateSemanticTablesProfile());
        Assert.Contains("font-weight:normal", html, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("font-style:normal", html, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("text-decoration-line:none", html, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("vertical-align:baseline", html, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("data-officeimo-excel-vertical-align=\"Superscript\"", html, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-excel-vertical-align=\"Subscript\"", html, StringComparison.Ordinal);
        Assert.Contains("<sub>Plain script</sub>", html, StringComparison.Ordinal);

        using ExcelDocument imported = HtmlConversionDocument
            .Parse(html, HtmlConversionDocumentOptions.CreateTrustedProfile())
            .ConvertToExcelWithEvidence()
            .RequireValue();
        ExcelSheet actual = Assert.Single(imported.Sheets);
        ExcelRichTextRun directOff = Assert.Single(actual.Cell(1, 1).GetRichText());
        Assert.False(directOff.Bold);
        Assert.False(directOff.Italic);
        Assert.False(directOff.Underline);
        Assert.False(directOff.Strikethrough);
        Assert.Equal(ExcelVerticalTextAlignment.Baseline, directOff.VerticalTextAlignment);
        Assert.Equal(ExcelVerticalTextAlignment.Superscript, actual.Cell(1, 1).GetStyle().VerticalTextAlignment);
        Assert.Equal(ExcelVerticalTextAlignment.Subscript, actual.Cell(2, 1).GetStyle().VerticalTextAlignment);
    }

    [Fact]
    public void ExcelSemanticHtmlKeepsTypedCellsWhenVisibleTextUsesInlineMarkup() {
        const string html = """
            <section class="officeimo-sheet" data-officeimo-sheet="Typed">
              <table><tbody><tr>
                <td data-officeimo-value-kind="number" data-officeimo-value="42" data-officeimo-excel-vertical-align="Superscript"><sup>42</sup></td>
                <td data-officeimo-value-kind="formula" data-officeimo-value="1+2"><em>3</em></td>
                <td data-officeimo-value-kind="boolean" data-officeimo-value="true"><strong>TRUE</strong></td>
                <td data-officeimo-value-kind="date-time" data-officeimo-value="2026-08-29T12:30:00" data-officeimo-excel-vertical-align="Subscript"><sub>29 August</sub></td>
                <td data-officeimo-value-kind="error" data-officeimo-value="#DIV/0!"><s>#DIV/0!</s></td>
              </tr></tbody></table>
            </section>
            """;

        using ExcelDocument imported = HtmlConversionDocument
            .Parse(html, HtmlConversionDocumentOptions.CreateTrustedProfile())
            .ConvertToExcelWithEvidence()
            .RequireValue();
        ExcelSheet sheet = Assert.Single(imported.Sheets);

        ExcelCellValueKind[] expectedKinds = {
            ExcelCellValueKind.Number,
            ExcelCellValueKind.Formula,
            ExcelCellValueKind.Boolean,
            ExcelCellValueKind.DateTime,
            ExcelCellValueKind.Error
        };
        for (int column = 1; column <= expectedKinds.Length; column++) {
            Assert.True(sheet.TryGetCellValueSnapshot(1, column, out ExcelNativeCellValueInfo? snapshot));
            Assert.Equal(expectedKinds[column - 1], snapshot!.Kind);
            Assert.Empty(sheet.Cell(1, column).GetRichText());
        }

        Assert.Equal("1+2", sheet.GetFormulaText(1, 2));
        Assert.Equal(ExcelVerticalTextAlignment.Superscript, sheet.Cell(1, 1).GetStyle().VerticalTextAlignment);
        Assert.Equal(ExcelVerticalTextAlignment.Subscript, sheet.Cell(1, 4).GetStyle().VerticalTextAlignment);
    }

    [Fact]
    public void PowerPointSemanticHtmlRoundTripRetainsNativeRunTypography() {
        using PowerPointDocument source = PowerPointDocument.Create();
        PowerPointTextRun authored = source.AddSlide().AddTextBox("Styled")
            .Paragraphs.Single().Runs.Single();
        authored.Bold = true;
        authored.Italic = true;
        authored.UnderlineStyle = PowerPointUnderlineStyle.WavyDouble;
        authored.StrikeStyle = PowerPointStrikeStyle.Double;
        authored.Capitalization = PowerPointCapitalization.SmallCaps;
        authored.BaselinePercent = 37.5D;
        authored.FontFamily = "Aptos";
        authored.FontSize = global::OfficeIMO.OfficeLength.Points(14.5D);
        authored.Color = OfficeColor.Parse("336699");

        string html = source.ToHtml(PowerPointHtmlExportOptions.CreateSemanticSlidesProfile());
        Assert.Contains("data-officeimo-powerpoint-underline=\"WavyDouble\"", html, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-powerpoint-strike=\"Double\"", html, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-powerpoint-capitalization=\"SmallCaps\"", html, StringComparison.Ordinal);

        HtmlConversionDocument prepared = HtmlConversionDocument.Parse(html, HtmlConversionDocumentOptions.CreateTrustedProfile());
        HtmlSemanticRun semanticRun = Assert.Single(prepared.CreateSemanticDocumentForConversion(HtmlCssMediaContext.Screen)
            .Sections.SelectMany(section => section.Blocks).SelectMany(block => block.Runs), run => run.Text == "Styled");
        Assert.True(semanticRun.Bold);
        Assert.True(semanticRun.Italic);
        Assert.Equal(OfficeTextDecorationStyle.Double, semanticRun.UnderlineStyle);
        Assert.Equal(OfficeTextDecorationStyle.Double, semanticRun.StrikethroughStyle);

        using PowerPointDocument imported = prepared
            .ConvertToPowerPointWithEvidence()
            .RequireValue();
        PowerPointTextRun actual = Assert.Single(imported.Slides).TextBoxes.Single()
            .Paragraphs.Single().Runs.Single();
        Assert.True(actual.Bold);
        Assert.True(actual.Italic);
        Assert.Equal(PowerPointUnderlineStyle.WavyDouble, actual.UnderlineStyle);
        Assert.Equal(PowerPointStrikeStyle.Double, actual.StrikeStyle);
        Assert.Equal(PowerPointCapitalization.SmallCaps, actual.Capitalization);
        Assert.Equal(37.5D, actual.BaselinePercent);
        Assert.Equal("Aptos", actual.FontFamily);
        Assert.Equal(14.5D, actual.FontSize?.ToPoints());
        Assert.Equal(OfficeColor.Parse("336699"), actual.Color);
    }

    [Fact]
    public void PowerPointSemanticHtmlRoundTripRetainsTableCellRunTypography() {
        using PowerPointDocument source = PowerPointDocument.Create();
        PowerPointTableCell cell = source.AddSlide().AddTable(1,1,global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(220),global::OfficeIMO.OfficeLength.Points(60)).GetCell(0, 0);
        cell.Text = "First";
        PowerPointParagraph paragraph = Assert.Single(cell.Paragraphs);
        PowerPointTextRun first = Assert.Single(paragraph.Runs);
        first.Bold = true;
        first.UnderlineStyle = PowerPointUnderlineStyle.WavyDouble;
        first.Capitalization = PowerPointCapitalization.SmallCaps;
        first.Language = "pl-PL";
        PowerPointTextRun second = paragraph.AddText("Second");
        second.Italic = true;
        second.StrikeStyle = PowerPointStrikeStyle.Double;
        second.BaselinePercent = -25D;
        second.FontFamily = "Aptos";
        second.Color = OfficeColor.Parse("336699");
        second.Hyperlink = new Uri("https://example.com/styled", UriKind.Absolute);

        string html = source.ToHtml(PowerPointHtmlExportOptions.CreateSemanticSlidesProfile());
        Assert.Contains("data-officeimo-layer-kind=\"table\"", html, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-powerpoint-underline=\"WavyDouble\"", html, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-powerpoint-strike=\"Double\"", html, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-powerpoint-run=\"true\"", html, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-powerpoint-language=\"pl-PL\"", html, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-powerpoint-hyperlink=\"https://example.com/styled\"", html, StringComparison.Ordinal);
        Assert.Contains("<a href=\"https://example.com/styled\">", html, StringComparison.Ordinal);

        HtmlConversionDocument prepared = HtmlConversionDocument
            .Parse(html, HtmlConversionDocumentOptions.CreateTrustedProfile());
        HtmlSemanticTableCell semanticCell = Assert.Single(Assert.Single(Assert.Single(
            prepared.CreateSemanticDocumentForConversion(HtmlCssMediaContext.Screen)
                .Sections.SelectMany(section => section.Blocks),
            block => block.Table != null).Table!.Rows).Cells);
        Assert.Equal(2, semanticCell.Runs.Count);

        using PowerPointDocument imported = prepared
            .ConvertToPowerPointWithEvidence()
            .RequireValue();
        PowerPointTextRun[] runs = imported.Slides.Single().Tables.Single().GetCell(0, 0)
            .Paragraphs.Single().Runs.ToArray();

        Assert.Equal(2, runs.Length);
        Assert.True(runs[0].Bold);
        Assert.Equal(PowerPointUnderlineStyle.WavyDouble, runs[0].UnderlineStyle);
        Assert.Equal(PowerPointCapitalization.SmallCaps, runs[0].Capitalization);
        Assert.Equal("pl-PL", runs[0].Language);
        Assert.True(runs[1].Italic);
        Assert.Equal(PowerPointStrikeStyle.Double, runs[1].StrikeStyle);
        Assert.Equal(-25D, runs[1].BaselinePercent);
        Assert.Equal("Aptos", runs[1].FontFamily);
        Assert.Equal(OfficeColor.Parse("336699"), runs[1].Color);
        Assert.Equal(new Uri("https://example.com/styled", UriKind.Absolute), runs[1].Hyperlink);
    }

    [Fact]
    public void PowerPointSemanticHtmlDoesNotActivatePolicyRejectedRunHyperlinks() {
        using PowerPointDocument source = PowerPointDocument.Create();
        PowerPointTextRun run = source.AddSlide().AddTextBox("Blocked")
            .Paragraphs.Single().Runs.Single();
        run.Hyperlink = new Uri("javascript:alert(1)", UriKind.Absolute);

        string html = source.ToHtml(PowerPointHtmlExportOptions.CreateSemanticSlidesProfile());

        Assert.Contains("data-officeimo-powerpoint-hyperlink=\"javascript:alert(1)\"", html, StringComparison.Ordinal);
        Assert.DoesNotContain("href=\"javascript:", html, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void PowerPointSemanticRunMetadataUsesThePreparedDocumentHyperlinkPolicy() {
        const string html = "<section class=\"officeimo-slide\" data-officeimo-slide=\"1\"><p>" +
            "<span data-officeimo-powerpoint-run=\"true\" data-officeimo-powerpoint-hyperlink=\"file://server/share\">Blocked</span>" +
            "<span data-officeimo-powerpoint-run=\"true\" data-officeimo-powerpoint-hyperlink=\"https://example.com/safe\">Allowed</span>" +
            "</p></section>";

        using PowerPointDocument imported = HtmlConversionDocument.Parse(html)
            .ConvertToPowerPointWithEvidence().RequireValue();
        PowerPointTextRun[] runs = imported.Slides.Single().TextBoxes.Single()
            .Paragraphs.SelectMany(paragraph => paragraph.Runs).ToArray();

        Assert.Null(Assert.Single(runs, run => run.Text == "Blocked").Hyperlink);
        Assert.Equal("https://example.com/safe", Assert.Single(runs, run => run.Text == "Allowed").Hyperlink?.AbsoluteUri);
    }

    [Fact]
    public void GenericPowerPointTableHtmlKeepsInheritedAndNestedInlineFormatting() {
        const string html = """
            <section class="officeimo-slide" data-officeimo-slide="1">
              <table><tr><td style="color:#336699">
                <span><strong>Bold</strong></span> <span><a href="https://example.com/linked">linked</a></span>
              </td></tr></table>
            </section>
            """;

        using PowerPointDocument imported = HtmlConversionDocument
            .Parse(html, HtmlConversionDocumentOptions.CreateTrustedProfile())
            .ConvertToPowerPointWithEvidence()
            .RequireValue();
        PowerPointTextRun[] runs = imported.Slides.Single().Tables.Single().GetCell(0, 0)
            .Paragraphs.SelectMany(paragraph => paragraph.Runs).ToArray();

        Assert.Contains(runs, run => run.Text.Contains("Bold", StringComparison.Ordinal)
            && run.Bold && run.Color == OfficeColor.Parse("336699"));
        Assert.Contains(runs, run => run.Text.Contains("linked", StringComparison.Ordinal)
            && run.Color == OfficeColor.Parse("336699")
            && run.Hyperlink == new Uri("https://example.com/linked", UriKind.Absolute));
    }

    [Fact]
    public void PowerPointSemanticHtmlRetainsLanguageOnAnOtherwisePlainTableRun() {
        using PowerPointDocument source = PowerPointDocument.Create();
        PowerPointTextRun authored = source.AddSlide().AddTable(1,1,global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(220),global::OfficeIMO.OfficeLength.Points(60))
            .GetCell(0, 0).Paragraphs.Single().Runs.Single();
        authored.Text = "Polski";
        authored.Language = "pl-PL";

        string html = source.ToHtml(PowerPointHtmlExportOptions.CreateSemanticSlidesProfile());
        Assert.Contains("data-officeimo-powerpoint-language=\"pl-PL\"", html, StringComparison.Ordinal);

        using PowerPointDocument imported = HtmlConversionDocument
            .Parse(html, HtmlConversionDocumentOptions.CreateTrustedProfile())
            .ConvertToPowerPointWithEvidence()
            .RequireValue();
        PowerPointTextRun actual = imported.Slides.Single().Tables.Single().GetCell(0, 0)
            .Paragraphs.Single().Runs.Single();
        Assert.Equal("pl-PL", actual.Language);
    }

    [Fact]
    public void PowerPointSemanticHtmlRoundTripRecreatesDynamicFieldsInAuthoredOrder() {
        using PowerPointDocument source = PowerPointDocument.Create();
        PowerPointParagraph paragraph = source.AddSlide().AddTextBox("Before ").Paragraphs.Single();
        paragraph.AddField("1", "slidenum", "{11111111-1111-1111-1111-111111111111}");
        paragraph.AddText(" after");

        string html = source.ToHtml(PowerPointHtmlExportOptions.CreateSemanticSlidesProfile());
        Assert.Contains("data-officeimo-powerpoint-field=\"true\"", html, StringComparison.Ordinal);

        using PowerPointDocument imported = HtmlConversionDocument
            .Parse(html, HtmlConversionDocumentOptions.CreateTrustedProfile())
            .ConvertToPowerPointWithEvidence()
            .RequireValue();
        IReadOnlyList<PowerPointParagraphInline> nodes = imported.Slides.Single().TextBoxes.Single()
            .Paragraphs.Single().InlineNodes;

        Assert.Equal(new[] { "Before ", "1", " after" }, nodes.Select(node => node.Text));
        PowerPointParagraphInline field = Assert.Single(nodes, node => node.Kind == PowerPointParagraphInlineKind.Field);
        Assert.Equal("slidenum", field.FieldType);
        Assert.Equal("{11111111-1111-1111-1111-111111111111}", field.FieldId);
    }

    [Fact]
    public void PowerPointSemanticHtmlRoundTripRetainsDynamicFieldTypography() {
        using PowerPointDocument source = PowerPointDocument.Create();
        PowerPointParagraph paragraph = source.AddSlide().AddTextBox("Before ").Paragraphs.Single();
        paragraph.AddField("1", "slidenum", "{11111111-1111-1111-1111-111111111111}", run => {
            run.Bold = true;
            run.UnderlineStyle = PowerPointUnderlineStyle.WavyDouble;
            run.BaselinePercent = 30D;
            run.FontFamily = "Aptos";
            run.Color = OfficeColor.Parse("336699");
            run.Hyperlink = new Uri("https://example.com/field", UriKind.Absolute);
        });

        string html = source.ToHtml(PowerPointHtmlExportOptions.CreateSemanticSlidesProfile());
        Assert.Contains("data-officeimo-powerpoint-field=\"true\"", html, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-powerpoint-underline=\"WavyDouble\"", html, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-powerpoint-baseline-percent=\"30\"", html, StringComparison.Ordinal);
        Assert.Contains("<a href=\"https://example.com/field\">", html, StringComparison.Ordinal);

        using PowerPointDocument imported = HtmlConversionDocument
            .Parse(html, HtmlConversionDocumentOptions.CreateTrustedProfile())
            .ConvertToPowerPointWithEvidence()
            .RequireValue();
        PowerPointParagraphInline field = Assert.Single(imported.Slides.Single().TextBoxes.Single()
            .Paragraphs.Single().InlineNodes, node => node.Kind == PowerPointParagraphInlineKind.Field);
        PowerPointTextRun formatting = Assert.IsType<PowerPointTextRun>(field.Run);

        Assert.True(formatting.Bold);
        Assert.Equal(PowerPointUnderlineStyle.WavyDouble, formatting.UnderlineStyle);
        Assert.Equal(30D, formatting.BaselinePercent);
        Assert.Equal("Aptos", formatting.FontFamily);
        Assert.Equal(OfficeColor.Parse("336699"), formatting.Color);
        Assert.Equal(new Uri("https://example.com/field", UriKind.Absolute), formatting.Hyperlink);
    }

    [Fact]
    public void InvalidNumericNativeStyleMetadataFallsBackWithoutThrowingAcrossOfficeTargets() {
        using WordDocument word = HtmlConversionDocument.Parse(
            "<p><span data-officeimo-word-underline=\"999\">Word</span></p>")
            .ConvertToWordWithEvidence().RequireValue();
        Assert.Null(Assert.Single(word.Paragraphs).Underline);

        using ExcelDocument excelSource = ExcelDocument.Create();
        excelSource.AddSheet("Text").Cell(1, 1).RichText(
            new ExcelRichTextRun("Ex") { Bold = true },
            new ExcelRichTextRun("cel") { Italic = true });
        string excelHtml = excelSource.ToHtml(ExcelHtmlExportOptions.CreateSemanticTablesProfile())
            .Replace("<span", "<span data-officeimo-excel-underline=\"999\"");
        using ExcelDocument excel = HtmlConversionDocument.Parse(excelHtml, HtmlConversionDocumentOptions.CreateTrustedProfile())
            .ConvertToExcelWithEvidence().RequireValue();
        Assert.All(Assert.Single(excel.Sheets).Cell(1, 1).GetRichText(), run => Assert.Null(run.UnderlineStyle));

        using PowerPointDocument powerPointSource = PowerPointDocument.Create();
        powerPointSource.AddSlide().AddTextBox("PowerPoint");
        string powerPointHtml = powerPointSource.ToHtml(PowerPointHtmlExportOptions.CreateSemanticSlidesProfile())
            .Replace("<span", "<span data-officeimo-powerpoint-underline=\"999\" data-officeimo-powerpoint-strike=\"999\" data-officeimo-powerpoint-capitalization=\"999\"");
        using PowerPointDocument powerPoint = HtmlConversionDocument.Parse(
            powerPointHtml, HtmlConversionDocumentOptions.CreateTrustedProfile())
            .ConvertToPowerPointWithEvidence().RequireValue();
        PowerPointTextRun run = powerPoint.Slides.Single().TextBoxes.Single().Paragraphs.Single().Runs.Single();
        Assert.Null(run.UnderlineStyle);
        Assert.Null(run.StrikeStyle);
        Assert.Null(run.Capitalization);
    }

    [Fact]
    public void SharedCssStringEscapingProtectsExcelAndPowerPointFontFamilies() {
        const string hostile = "Bad\\';color:red;/*\nNext";
        string quoted = OfficeHtmlText.QuoteCssString(hostile);
        Assert.StartsWith("'Bad\\\\\\'", quoted, StringComparison.Ordinal);
        Assert.Contains("\\A ", quoted, StringComparison.Ordinal);
        Assert.EndsWith("'", quoted, StringComparison.Ordinal);

        using ExcelDocument excel = ExcelDocument.Create();
        excel.AddSheet("Text").Cell(1, 1).Value("Excel").FontFamily(hostile);
        string excelHtml = excel.ToHtml(ExcelHtmlExportOptions.CreateSemanticTablesProfile());
        Assert.Contains(OfficeHtmlText.EscapeAttribute(quoted), excelHtml, StringComparison.Ordinal);

        using PowerPointDocument powerPoint = PowerPointDocument.Create();
        powerPoint.AddSlide().AddTextBox("PowerPoint").Paragraphs[0].Runs[0].FontFamily = hostile;
        string powerPointHtml = powerPoint.ToHtml(PowerPointHtmlExportOptions.CreateSemanticSlidesProfile());
        Assert.Contains(OfficeHtmlText.EscapeAttribute(quoted), powerPointHtml, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("\"ACME, Sans\", Arial", "ACME, Sans")]
    [InlineData("'O\\'Brien Sans', serif", "O'Brien Sans")]
    [InlineData("ACME\\, Sans, Arial", "ACME, Sans")]
    public void SharedCssFontFamilyParsingPreservesQuotedAndEscapedFamilyNames(string css, string expected) {
        Assert.Equal(expected, HtmlRenderCssValues.FirstFontFamily(css));
    }

    [Fact]
    public void HtmlToOneNotePreservesQuotedFontFamilyNamesContainingCommas() {
        const string html = "<p><span style='font-family:\"ACME, Sans\", Arial'>Styled</span></p>";

        OneNoteSection section = HtmlConversionDocument.Parse(html).ConvertToOneNoteSectionWithEvidence().RequireValue();
        OneNoteTextRun run = Assert.Single(Assert.Single(Assert.Single(section.Pages).Outlines).Children
            .OfType<OneNoteParagraph>().Single().Runs);

        Assert.Equal("ACME, Sans", run.Style.FontFamily);
    }

    [Fact]
    public void HtmlToOneNoteRetainsRepresentableRunTypography() {
        const string html = """
            <p><span style="font-family:'Aptos';font-size:14pt;color:#336699;background-color:#FFF2CC;"
                ><strong><em><u><s><sup>Styled</sup></s></u></em></strong></span></p>
            """;

        OneNoteSection section = HtmlConversionDocument.Parse(html).ConvertToOneNoteSectionWithEvidence().RequireValue();
        OneNoteTextRun run = Assert.Single(Assert.Single(Assert.Single(section.Pages).Outlines).Children
            .OfType<OneNoteParagraph>().Single().Runs);

        Assert.True(run.Style.Bold);
        Assert.True(run.Style.Italic);
        Assert.True(run.Style.Underline);
        Assert.True(run.Style.Strikethrough);
        Assert.True(run.Style.Superscript);
        Assert.NotEqual(true, run.Style.Subscript);
        Assert.Equal("Aptos", run.Style.FontFamily);
        Assert.Equal(14D, run.Style.FontSize);
        Assert.Equal(0xFF336699U, run.Style.ColorArgb);
        Assert.Equal(0xFFFFF2CCU, run.Style.HighlightColorArgb);
    }

    [Fact]
    public void HtmlToOneNoteResolvesInheritedRelativeAndKeywordFontSizes() {
        const string html = "<p style='font-size:20px'>Root <span style='font-size:150%'>Percent</span> "
            + "<span style='font-size:1.5em'>Em</span> <span style='font-size:2rem'>Rem</span> "
            + "<span style='font-size:small'>Small</span></p>";

        OneNoteParagraph paragraph = Assert.Single(Assert.Single(Assert.Single(
            HtmlConversionDocument.Parse(html).ConvertToOneNoteSectionWithEvidence().RequireValue().Pages).Outlines)
            .Children.OfType<OneNoteParagraph>());

        void AssertFontSize(string text, double expected) {
            double? actual = Assert.Single(paragraph.Runs, run => run.Text == text).Style.FontSize;
            Assert.True(actual.HasValue);
            Assert.Equal(expected, actual.Value, 6);
        }
        AssertFontSize("Root ", 15D);
        AssertFontSize("Percent", 22.5D);
        AssertFontSize("Em", 22.5D);
        AssertFontSize("Rem", 24D);
        AssertFontSize("Small", 10.68D);
    }

    [Fact]
    public void HtmlBlockBackgroundDoesNotBecomeOneNoteRunHighlightButInlineBackgroundDoes() {
        const string html = "<p style=\"background-color:#112233\">Plain <span style=\"background-color:#FFF2CC\">Marked</span></p>";

        OneNoteSection section = HtmlConversionDocument.Parse(html).ConvertToOneNoteSectionWithEvidence().RequireValue();
        OneNoteTextRun[] runs = Assert.Single(Assert.Single(Assert.Single(section.Pages).Outlines).Children
            .OfType<OneNoteParagraph>()).Runs.ToArray();

        Assert.Null(Assert.Single(runs, run => run.Text == "Plain ").Style.HighlightColorArgb);
        Assert.Equal(0xFFFFF2CCU, Assert.Single(runs, run => run.Text == "Marked").Style.HighlightColorArgb);
    }

    [Fact]
    public void OneNoteSemanticHtmlRoundTripRetainsNativeRunTypography() {
        var source = new OneNoteSection { Name = "Text" };
        var page = new OneNotePage { Title = "Styled" };
        var paragraph = new OneNoteParagraph();
        var authored = new OneNoteTextRun { Text = "Styled" };
        authored.Style.FontFamily = "Aptos";
        authored.Style.FontSize = 14D;
        authored.Style.ColorArgb = 0xFF336699U;
        authored.Style.HighlightColorArgb = 0xFFFFF2CCU;
        authored.Style.Bold = true;
        authored.Style.Italic = true;
        authored.Style.Underline = true;
        authored.Style.Strikethrough = true;
        authored.Style.Subscript = true;
        paragraph.Runs.Add(authored);
        page.DirectContent.Add(paragraph);
        source.Pages.Add(page);

        HtmlTextConversionResult exported = source.ConvertToHtmlWithEvidence();
        Assert.Contains("font-family:&quot;Aptos&quot;", exported.Value, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("font-size:14pt", exported.Value, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("color:#336699", exported.Value, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("background-color:#FFF2CC", exported.Value, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("<u><s>", exported.Value, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("<sub", exported.Value, StringComparison.OrdinalIgnoreCase);

        OneNoteSection imported = HtmlConversionDocument.Parse(exported.Value).ConvertToOneNoteSectionWithEvidence().RequireValue();
        OneNoteTextRun actual = Assert.Single(imported.Pages.SelectMany(importedPage => importedPage.Outlines)
            .SelectMany(outline => outline.Children).OfType<OneNoteParagraph>()
            .SelectMany(item => item.Runs), item => item.Text == "Styled" && item.Style.ColorArgb == 0xFF336699U);
        Assert.Equal("Aptos", actual.Style.FontFamily);
        Assert.Equal(14D, actual.Style.FontSize);
        Assert.Equal(0xFF336699U, actual.Style.ColorArgb);
        Assert.Equal(0xFFFFF2CCU, actual.Style.HighlightColorArgb);
        Assert.True(actual.Style.Bold);
        Assert.True(actual.Style.Italic);
        Assert.True(actual.Style.Underline);
        Assert.True(actual.Style.Strikethrough);
        Assert.True(actual.Style.Subscript);
    }

    [Fact]
    public void StyledHtmlToPdfToEveryImageFormatKeepsAVisualArtifact() {
        const string html = """
            <p style="font-family:'Aptos';font-size:24px;color:#336699;font-weight:700;font-style:italic">
              <span style="text-decoration-line:underline line-through;text-decoration-style:wavy">Styled</span>
              <sup>Super</sup><sub>Sub</sub>
            </p>
            """;
        PdfDocumentConversionResult pdf = HtmlConversionDocument.Parse(html).ConvertToPdfWithEvidence();
        Assert.True(pdf.ToBytes().Length > 100);

        foreach (OfficeImageExportFormat format in new[] {
                     OfficeImageExportFormat.Png,
                     OfficeImageExportFormat.Svg,
                     OfficeImageExportFormat.Jpeg,
                     OfficeImageExportFormat.Tiff,
                     OfficeImageExportFormat.Webp
                 }) {
            OfficeImageExportResult image = Assert.Single(pdf.ToImages(new PdfImageExportOptions { Format = format }));
            Assert.Equal(format, image.Format);
            Assert.True(image.Bytes.Length > 32);
        }
    }

    [Fact]
    public void StyledWordDocumentReachesEveryDirectAndPdfBackedImageFormat() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("Styled").Bold().Italic()
            .Underline(WordUnderlineStyle.WavyDouble).DoubleStrikethrough()
            .Superscript().FontFamily("Aptos").FontSize(global::OfficeIMO.OfficeLength.Points(18)).Color(OfficeColor.Parse("336699"));
        OfficeImageExportFormat[] formats = {
            OfficeImageExportFormat.Png,
            OfficeImageExportFormat.Svg,
            OfficeImageExportFormat.Jpeg,
            OfficeImageExportFormat.Tiff,
            OfficeImageExportFormat.Webp
        };

        foreach (OfficeImageExportFormat format in formats) {
            OfficeImageExportResult direct = Assert.Single(document.ToImages(new WordImageExportOptions { Format = format }));
            Assert.True(direct.Bytes.Length > 32);
        }

        using PdfDocument pdf = document.ToPdf();
        foreach (OfficeImageExportFormat format in formats) {
            OfficeImageExportResult flattened = Assert.Single(pdf.ToImages(new PdfImageExportOptions { Format = format }));
            Assert.True(flattened.Bytes.Length > 32);
        }
    }

    [Fact]
    public void ConversionCatalogAdvertisesEverySharedImageFormatForEveryImageSource() {
        string[] sources = { "docx", "xlsx", "pptx", "html", "onenote", "visio", "email", "epub", "odt", "ods", "odp", "pdf" };
        string[] formats = { "png", "svg", "jpeg", "tiff", "webp" };

        foreach (string source in sources) {
            foreach (string format in formats) {
                OfficeConversionCapability? route = OfficeConversionCapabilityCatalog.Find(source + "-" + format);
                Assert.NotNull(route);
                Assert.Equal(OfficeConversionFidelityKind.FixedLayout, route!.Fidelity);
                Assert.Equal("IReadOnlyList<OfficeImageExportResult>", route.ResultContract);
                Assert.Equal(
                    format == "svg"
                        ? OfficeConversionTextFormattingKind.VectorAppearance
                        : OfficeConversionTextFormattingKind.FlattenedRaster,
                    route.TextFormatting);
                Assert.False(string.IsNullOrWhiteSpace(route.TextFormattingContract));
            }
        }
    }

    [Fact]
    public void EveryAdvertisedConversionDeclaresItsTextFormattingContract() {
        Assert.NotEmpty(OfficeConversionCapabilityCatalog.All);
        Assert.All(OfficeConversionCapabilityCatalog.All, route => {
            Assert.NotEqual(OfficeConversionTextFormattingKind.Unspecified, route.TextFormatting);
            Assert.False(string.IsNullOrWhiteSpace(route.TextFormattingContract));
            if (route.Source == "PDF" && route.Target is not ("PNG" or "SVG" or "JPEG" or "TIFF" or "WebP")) {
                Assert.Equal(OfficeConversionTextFormattingKind.ReconstructedFromFixedLayout, route.TextFormatting);
            }
            if (route.Target == "PDF") {
                OfficeConversionTextFormattingKind expected = route.Id is "ebook-cbz-pdf" or "ebook-cbt-pdf" or "ebook-cb7-pdf" or "ebook-cbr-pdf"
                    ? OfficeConversionTextFormattingKind.FlattenedRaster
                    : OfficeConversionTextFormattingKind.FixedLayoutAppearance;
                Assert.Equal(expected, route.TextFormatting);
            }
        });
    }

    [Fact]
    public void AdjacentDocumentConvertersDeclareTheirActualFormattingBoundary() {
        string[] syntaxSubsetRoutes = {
            "adf-markdown", "markdown-adf", "adf-html", "html-adf",
            "markdown-confluence", "html-confluence", "confluence-markdown", "confluence-html"
        };

        Assert.All(syntaxSubsetRoutes, id => {
            OfficeConversionCapability route = Assert.IsType<OfficeConversionCapability>(
                OfficeConversionCapabilityCatalog.Find(id));
            Assert.Equal(OfficeConversionTextFormattingKind.SyntaxSubset, route.TextFormatting);
        });

        Assert.All(new[] { "officemarkup-docx", "officemarkup-xlsx", "officemarkup-pptx" }, id => {
            OfficeConversionCapability route = Assert.IsType<OfficeConversionCapability>(
                OfficeConversionCapabilityCatalog.Find(id));
            Assert.Equal(OfficeConversionTextFormattingKind.EditableEquivalent, route.TextFormatting);
        });

        Assert.Equal(OfficeConversionInputKind.ObjectModel,
            OfficeConversionCapabilityCatalog.Find("confluence-markdown")!.InputKind);
        Assert.Equal(OfficeConversionInputKind.ObjectModel,
            OfficeConversionCapabilityCatalog.Find("confluence-html")!.InputKind);

        Assert.All(new[] { "project-html", "project-docx", "project-pptx", "project-xlsx" }, id =>
            Assert.Equal(OfficeConversionTextFormattingKind.GeneratedReport,
                OfficeConversionCapabilityCatalog.Find(id)!.TextFormatting));

        Assert.Equal(OfficeConversionTextFormattingKind.DataOnly,
            OfficeConversionCapabilityCatalog.Find("csv-xlsx")!.TextFormatting);
        Assert.Equal(OfficeConversionTextFormattingKind.DataOnly,
            OfficeConversionCapabilityCatalog.Find("xlsx-csv")!.TextFormatting);
    }
}
