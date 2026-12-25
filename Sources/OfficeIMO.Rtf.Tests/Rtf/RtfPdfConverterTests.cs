using OfficeIMO.Drawing;
using OfficeIMO.Rtf;
using OfficeIMO.Rtf.Pdf;
using OfficeIMO.TestAssets;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using PdfCore = OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Rtf;

public class RtfPdfConverterTests {
    [Fact]
    public void RtfToPdfOptionsRejectNegativeSystemFontBudget() {
        RtfDocument document = RtfDocument.Create();
        document.AddParagraph("bounded font resolution");

        Assert.Throws<ArgumentOutOfRangeException>(() => (document.ToPdf(new RtfPdfExportOptions {
            MaxSystemFontFamilies = -1
        })).ToBytes());
    }

    [Fact]
    public void RtfDocument_ToPdfDocument_ResourcePolicyControlsSystemFontEmbedding() {
        string? installedFamily = new[] { "Arial", "Calibri", "Liberation Sans", "DejaVu Sans" }
            .FirstOrDefault(candidate => PdfCore.PdfEmbeddedFontFamily.TryFromSystem(candidate, out _));
        if (installedFamily == null) return;

        RtfDocument document = RtfDocument.Create();
        int fontId = document.AddFont(installedFamily);
        document.Settings.DefaultFont(fontId);
        RtfRun run = document.AddParagraph().AddText("RTF font policy marker");
        run.FontId = fontId;

        PdfCore.PdfDocument portable = document.ToPdf(new RtfPdfExportOptions {
            PdfOptions = { ResourcePolicy = PdfCore.PdfResourcePolicy.CreatePortableDeterministic() }
        });
        PdfCore.PdfDocument trusted = document.ToPdf(new RtfPdfExportOptions {
            PdfOptions = { ResourcePolicy = PdfCore.PdfResourcePolicy.CreateTrustedHost() }
        });

        Assert.Empty(portable.Options.EmbeddedFonts);
        Assert.NotEmpty(trusted.Options.EmbeddedFonts);
        Assert.Contains("RTF font policy marker", PdfCore.PdfReadDocument.Open(portable.ToBytes()).ExtractText(), StringComparison.Ordinal);
        Assert.Contains("RTF font policy marker", PdfCore.PdfReadDocument.Open(trusted.ToBytes()).ExtractText(), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RtfDocument_ToPdfDocument_DocumentFontPolicyKeepsLibraryEmbeddingIndependent(bool embedDefaultFonts) {
        string? installedFamily = new[] { "Arial", "Calibri", "Liberation Sans", "DejaVu Sans" }
            .FirstOrDefault(candidate => PdfCore.PdfEmbeddedFontFamily.TryFromSystem(candidate, out _));
        if (installedFamily == null) return;

        RtfDocument document = RtfDocument.Create();
        int fontId = document.AddFont(installedFamily);
        document.Settings.DefaultFont(fontId);
        document.AddParagraph().AddText("RTF document font boundary").FontId = fontId;
        PdfCore.PdfResourcePolicy policy = PdfCore.PdfResourcePolicy.CreateDefault();
        policy.AllowDocumentFontEmbedding = false;

        PdfCore.PdfDocument converted = document.ToPdf(new RtfPdfExportOptions {
            PdfOptions = new PdfCore.PdfCreateOptions { EmbedDefaultFonts = embedDefaultFonts, ResourcePolicy = policy }
        });

        if (embedDefaultFonts) Assert.NotEmpty(converted.Options.EmbeddedFonts);
        else Assert.Empty(converted.Options.EmbeddedFonts);
        Assert.Contains("RTF document font boundary", PdfCore.PdfReadDocument.Open(converted.ToBytes()).ExtractText(), StringComparison.Ordinal);
    }

    [Fact]
    public void RtfDocument_ToPdfDocument_CountsDistinctSystemFontFamiliesOnce() {
        string? installedFamily = new[] { "Arial", "Calibri", "Liberation Sans", "DejaVu Sans" }
            .FirstOrDefault(candidate => PdfCore.PdfEmbeddedFontFamily.TryFromSystem(candidate, out _));
        if (installedFamily == null) return;

        RtfDocument document = RtfDocument.Create();
        int missingFontId = document.AddFont("OfficeIMO Definitely Missing Font");
        document.Settings.DefaultFont(missingFontId);
        int installedFontId = document.AddFont(installedFamily);
        document.AddParagraph().AddText("missing default").FontId = missingFontId;
        document.AddParagraph().AddText("installed run").FontId = installedFontId;

        PdfCore.PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(new RtfPdfExportOptions {
            MaxSystemFontFamilies = 2,
            PdfOptions = { ResourcePolicy = PdfCore.PdfResourcePolicy.CreateTrustedHost() }
        });

        Assert.DoesNotContain(result.Warnings, warning => warning.Code == "SystemFontResolutionLimitExceeded");
        Assert.Contains(result.Value.Options.EmbeddedFonts.Keys, slot =>
            result.Value.Options.EmbeddedFontFamilySlotMatches(slot, installedFamily));
    }

    [Fact]
    public void RtfDocument_ToPdfDocument_UnrelatedPdfOptionsPreserveRtfDefaultFont() {
        string? installedFamily = new[] { "Arial", "Calibri", "Liberation Sans", "DejaVu Sans" }
            .FirstOrDefault(candidate => PdfCore.PdfEmbeddedFontFamily.TryFromSystem(candidate, out _));
        if (installedFamily == null) return;

        RtfDocument document = RtfDocument.Create();
        int fontId = document.AddFont(installedFamily);
        document.Settings.DefaultFont(fontId);
        document.AddParagraph("RTF configured default marker");
        var callerPdfOptions = new PdfCore.PdfCreateOptions { ResourcePolicy = PdfCore.PdfResourcePolicy.CreateTrustedHost(),
            CompressContentStreams = false
        };

        PdfCore.PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(new RtfPdfExportOptions {
            PdfOptions = callerPdfOptions
        });

        Assert.False(callerPdfOptions.HasExplicitDefaultFont);
        Assert.Empty(callerPdfOptions.EmbeddedFonts);
        Assert.True(result.Value.Options.EmbeddedFontFamilySlotMatches(result.Value.Options.DefaultFont, installedFamily));
        Assert.Equal(result.Value.Options.DefaultFont, result.Value.Options.PageSetup.Header.StandardFont);
        Assert.Equal(result.Value.Options.DefaultFont, result.Value.Options.PageSetup.Footer.StandardFont);
        Assert.False(result.Value.Options.HasExplicitDefaultFont);
        Assert.False(result.Value.Options.PageSetup.Header.HasExplicitStandardFont);
        Assert.False(result.Value.Options.PageSetup.Footer.HasExplicitStandardFont);
    }

    [Fact]
    public void RtfDocument_ToPdfDocument_ExplicitPdfDefaultFontOverridesRtfDefaultFont() {
        RtfDocument document = RtfDocument.Create();
        document.Settings.DefaultFont(0);
        document.AddParagraph("RTF explicit PDF default marker");
        var callerPdfOptions = new PdfCore.PdfCreateOptions { ResourcePolicy = PdfCore.PdfResourcePolicy.CreatePortableDeterministic(),
            DefaultFont = PdfCore.PdfStandardFont.Courier,
            PageSetup = { Header = { StandardFont = PdfCore.PdfStandardFont.TimesRoman } }
        };

        PdfCore.PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(new RtfPdfExportOptions {
            PdfOptions = callerPdfOptions
        });

        Assert.True(callerPdfOptions.HasExplicitDefaultFont);
        Assert.Equal(PdfCore.PdfStandardFont.Courier, result.Value.Options.DefaultFont);
        Assert.Equal(PdfCore.PdfStandardFont.TimesRoman, result.Value.Options.PageSetup.Header.StandardFont);
        Assert.Equal(PdfCore.PdfStandardFont.Courier, result.Value.Options.PageSetup.Footer.StandardFont);
        Assert.True(result.Value.Options.PageSetup.Header.HasExplicitStandardFont);
        Assert.False(result.Value.Options.PageSetup.Footer.HasExplicitStandardFont);
    }

    [Fact]
    public void RtfDocument_ToPdfDocument_ReportsFontSlotExhaustionAndUsesDefaultRunSlot() {
        int[] scalars = Enumerable.Range(32, 95).ToArray();
        var pdfOptions = new PdfCore.PdfCreateOptions { ResourcePolicy = PdfCore.PdfResourcePolicy.CreateTrustedHost(), TextFallbacks = PdfCore.PdfTextFallbackFeatures.None,
            DefaultFont = PdfCore.PdfStandardFont.Helvetica,
            DefaultFontSize = OfficeLength.Points(10)
        };
        pdfOptions.RegisterFontFamily(PdfCore.PdfStandardFont.Helvetica, new PdfCore.PdfEmbeddedFontFamily("Caller Sans",
            ManagedTextShapingTestAssets.CreateFontWithUniformAdvance(1000, 500, scalars)));
        pdfOptions.RegisterFontFamily(PdfCore.PdfStandardFont.TimesRoman, new PdfCore.PdfEmbeddedFontFamily("Caller Serif",
            ManagedTextShapingTestAssets.CreateFontWithUniformAdvance(1000, 700, scalars)));
        pdfOptions.RegisterFontFamily(PdfCore.PdfStandardFont.Courier, new PdfCore.PdfEmbeddedFontFamily("Caller Mono",
            ManagedTextShapingTestAssets.CreateFontWithUniformAdvance(1000, 900, scalars)));
        var callerFontsBefore = pdfOptions.EmbeddedFonts.ToDictionary(entry => entry.Key,
            entry => new { entry.Value.Bytes, entry.Value.FontName });

        RtfDocument document = RtfDocument.Create();
        document.Settings.DefaultFont(0);
        int runFontId = document.AddFont("Arial");
        RtfRun run = document.AddParagraph().AddText("AB");
        run.FontId = runFontId;
        run.FontSize = OfficeLength.Points(10);
        byte[] sourceBefore = document.ToBytes();

        PdfCore.PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(new RtfPdfExportOptions {
            PdfOptions = pdfOptions
        });

        PdfCore.PdfConversionWarning warning = Assert.Single(result.Warnings, item =>
            item.Details.TryGetValue("fontFamily", out string? family) && family == "Arial");
        Assert.Equal("FontFamilySlotExhausted", warning.Code);
        Assert.Equal("Helvetica", warning.Details["fallbackSlot"]);
        byte[] bytes = result.ToBytes();
        using PdfPigDocument actual = PdfPigDocument.Open(bytes);
        Assert.Equal(1, actual.NumberOfPages);
        var letters = actual.GetPage(1).Letters;
        Assert.Equal("AB", string.Concat(letters.Select(letter => letter.Value)));
        Assert.All(letters, letter => {
            Assert.Contains("CallerSans", letter.FontName, StringComparison.OrdinalIgnoreCase);
            Assert.Equal(10D, letter.PointSize, 3);
        });
        Assert.Equal(5D, letters[1].StartBaseLine.X - letters[0].StartBaseLine.X, 3);
        Assert.Equal(sourceBefore, document.ToBytes());
        Assert.Equal(PdfCore.PdfStandardFont.Helvetica, pdfOptions.DefaultFont);
        Assert.Equal(10D, pdfOptions.DefaultFontSize.ToPoints());
        Assert.Equal(callerFontsBefore.Count, pdfOptions.EmbeddedFonts.Count);
        foreach (var callerFont in callerFontsBefore) {
            Assert.Equal(callerFont.Value.Bytes, pdfOptions.EmbeddedFonts[callerFont.Key].Bytes);
            Assert.Equal(callerFont.Value.FontName, pdfOptions.EmbeddedFonts[callerFont.Key].FontName);
        }
    }

    [Fact]
    public void RtfDocument_ToPdfDocument_Renders_Paragraphs_Runs_And_PageSetup() {
        RtfDocument document = RtfDocument.Create();
        document.Properties.Title = "RTF PDF";
        document.Properties.Author = "OfficeIMO";
        document.PageSetup.PaperSize(OfficeLength.Points(595), OfficeLength.Points(842));
        document.PageSetup.Margins(left: OfficeLength.Points(72), right: OfficeLength.Points(72), top: OfficeLength.Points(36), bottom: OfficeLength.Points(36));
        int red = document.AddColor(200, 20, 30);
        int mono = document.AddFont("Courier New");

        RtfParagraph paragraph = document.AddParagraph();
        paragraph.Alignment(OfficeAlignment.Center);
        paragraph.AddText("Hello ");
        paragraph.AddText("bold").Bold().Color(red).FontSize(OfficeLength.Points(16));
        paragraph.AddLineBreak();
        RtfRun monoRun = paragraph.AddText("mono");
        monoRun.FontId = mono;

        byte[] pdf = (document.ToPdf()).ToBytes();
        string text = PdfCore.PdfDocument.Load(new System.IO.MemoryStream(pdf)).ExtractText();

        Assert.StartsWith("%PDF-", Encoding.ASCII.GetString(pdf, 0, 5), StringComparison.Ordinal);
        Assert.Contains("Hello", text, StringComparison.Ordinal);
        Assert.Contains("bold", text, StringComparison.Ordinal);
        Assert.Contains("mono", text, StringComparison.Ordinal);
    }

    [Fact]
    public void RtfString_ToPdfDocument_Renders_Field_Result_Text() {
        const string rtf = @"{\rtf1\ansi Parsed {\field{\*\fldinst HYPERLINK ""https://evotec.xyz/rtf"" \\o ""Screen tip""}{\fldrslt link}} text\par}";

        byte[] pdf = (ParseRtf(rtf).ToPdf()).ToBytes();
        string text = PdfCore.PdfDocument.Load(new System.IO.MemoryStream(pdf)).ExtractText();

        Assert.Contains("Parsed", text, StringComparison.Ordinal);
        Assert.Contains("link", text, StringComparison.Ordinal);
        Assert.Contains("text", text, StringComparison.Ordinal);

        PdfCore.PdfDocumentInfo info = PdfCore.PdfInspector.Inspect(pdf);
        PdfCore.PdfLinkAnnotation link = Assert.Single(info.GetLinkAnnotationsByUri("https://evotec.xyz/rtf"));
        Assert.Equal("Screen tip", link.Contents);
        Assert.True(link.Width > 0);
        Assert.True(link.Height > 0);
    }

    [Fact]
    public void RtfString_ToPdfDocument_Renders_Internal_Hyperlink_Field_As_Bookmark_Link() {
        const string rtf = @"{\rtf1\ansi\pard {\*\bkmkstart Target}Target{\*\bkmkend Target}\par\pard Jump {\field{\*\fldinst HYPERLINK \\l ""Target"" \\o ""Jump tip""}{\fldrslt link}}\par}";

        byte[] pdf = (ParseRtf(rtf).ToPdf()).ToBytes();
        PdfCore.PdfDocumentInfo info = PdfCore.PdfInspector.Inspect(pdf);

        Assert.Contains("Target", info.NamedDestinationNames);
        PdfCore.PdfLinkAnnotation link = Assert.Single(info.GetLinkAnnotationsByDestinationName("Target"));
        Assert.Equal("Jump tip", link.Contents);
        Assert.True(link.Width > 0);
        Assert.True(link.Height > 0);
    }

    [Fact]
    public void RtfDocument_ToPdfDocument_Skips_Hidden_Text_Unless_Requested() {
        RtfDocument document = RtfDocument.Create();
        RtfParagraph paragraph = document.AddParagraph();
        paragraph.AddText("Visible ");
        paragraph.AddText("Hidden").Hidden();

        string defaultText = PdfCore.PdfReadDocument.Open((document.ToPdf()).ToBytes()).ExtractText();
        string includedText = PdfCore.PdfReadDocument.Open((document.ToPdf(new RtfPdfExportOptions {
            Content = RtfPdfContent.All
        })).ToBytes()).ExtractText();

        Assert.Contains("Visible", defaultText, StringComparison.Ordinal);
        Assert.DoesNotContain("Hidden", defaultText, StringComparison.Ordinal);
        Assert.Contains("Hidden", includedText, StringComparison.Ordinal);
    }

    [Fact]
    public void RtfDocument_ToPdfDocumentResult_ReturnsPdfDocumentAndReportSnapshot() {
        RtfDocument document = RtfDocument.Create();
        document.AddHeader().AddParagraph("Skipped header");
        RtfParagraph paragraph = document.AddParagraph();
        paragraph.AddText("Visible ");
        paragraph.AddText("Hidden").Hidden();
        paragraph.AddFootnote("1", "Skipped note");
        document.AddTable(1, 1).Rows[0].Cells[0].AddParagraph("Skipped table");
        document.AddImage(new byte[] { 0x01, 0x02, 0x03 }, options: new RtfImageOptions { Format = OfficeImageFormat.Emf });

        var options = new RtfPdfExportOptions {
            Content = RtfPdfContent.Default & ~RtfPdfContent.HeaderFooters & ~RtfPdfContent.Notes & ~RtfPdfContent.Tables
        };

        PdfCore.PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(options);
        PdfCore.PdfDocument processed = result.Value.Edited(copy => copy.UpdateProperties(new global::OfficeIMO.Pdf.PdfDocumentProperties { Title = "Processed RTF PDF" }, new global::OfficeIMO.Pdf.PdfMetadataUpdateOptions { AppendRevision = true }));

        Assert.True(result.HasWarnings);
        Assert.Contains(result.Warnings, warning => warning.Converter == "OfficeIMO.Rtf.Pdf" && warning.Code == "HeaderFooterSkipped");
        Assert.Contains(result.Warnings, warning => warning.Code == "HiddenTextSkipped");
        Assert.Contains(result.Warnings, warning => warning.Code == "NotesSkipped");
        Assert.Contains(result.Warnings, warning => warning.Code == "TableSkipped");
        PdfCore.PdfConversionWarning imageWarning = Assert.Single(result.Warnings, warning => warning.Code == "unsupported-image");
        Assert.Equal("Emf", imageWarning.Details["Format"]);
        Assert.Equal("Processed RTF PDF", processed.Inspect().Properties.Title);

        string text = PdfCore.PdfReadDocument.Open(result.ToBytes()).ExtractText();
        Assert.Contains("Visible", text, StringComparison.Ordinal);
        Assert.DoesNotContain("Hidden", text, StringComparison.Ordinal);
        Assert.DoesNotContain("Skipped note", text, StringComparison.Ordinal);
        Assert.DoesNotContain("Skipped table", text, StringComparison.Ordinal);
        Assert.DoesNotContain("Skipped header", text, StringComparison.Ordinal);
    }

    [Fact]
    public void PdfPreservesColoredUnderlinesAndReportsUnsupportedPatterns() {
        RtfDocument document = RtfDocument.Create();
        RtfRun run = document.AddParagraph().AddText("Colored");
        run.UnderlineStyle = OfficeTextDecorationStyle.Wavy;
        run.UnderlineColor = OfficeColor.Red;

        var result = document.ConvertToPdfWithEvidence();
        var block = Assert.IsType<PdfCore.RichParagraphBlock>(Assert.Single(result.Value.Blocks));
        var projected = Assert.Single(block.Runs);
        Assert.Equal(OfficeTextDecorationStyle.Wavy, projected.UnderlineStyle);
        Assert.Equal(OfficeColor.Red, projected.DecorationColor);
        Assert.DoesNotContain(result.Warnings, warning => warning.Code == "RunFormattingFlattened");

        run.UnderlineStyle = OfficeTextDecorationStyle.WavyDouble;
        var fallback = document.ConvertToPdfWithEvidence();
        Assert.Contains(fallback.Warnings, warning => warning.Code == "RunFormattingFlattened"
            && warning.Details["Features"].Contains("underline-style-or-color"));
    }

    [Fact]
    public void RtfDocument_ToPdfDocumentResult_ReportsFlattenedCharacterFormatting() {
        RtfDocument document = RtfDocument.Create();
        RtfRun run = document.AddParagraph().AddText("Formatted");
        run.UnderlineStyle = OfficeTextDecorationStyle.Double;
        run.StrikethroughStyle = OfficeTextDecorationStyle.Double;
        run.CapsStyle = RtfCapsStyle.SmallCaps;
        run.CharacterScalePercent = 80;
        run.Outline = true;
        run.LanguageId = 1045;
        run.RevisionKind = RtfRevisionKind.Inserted;

        PdfCore.PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence();

        PdfCore.PdfConversionWarning warning = Assert.Single(
            result.Warnings,
            item => item.Code == "RunFormattingFlattened");
        Assert.Equal(nameof(RtfConversionAction.Flattened), warning.Details["RtfAction"]);
        var block = Assert.IsType<PdfCore.RichParagraphBlock>(Assert.Single(result.Value.Blocks));
        Assert.Equal("FORMATTED", string.Concat(block.Runs.Select(item => item.Text)));
        Assert.All(block.Runs, projected => {
            Assert.Equal(OfficeTextDecorationStyle.Double, projected.UnderlineStyle);
            Assert.Equal(OfficeTextDecorationStyle.Double, projected.StrikethroughStyle);
        });
        Assert.DoesNotContain("underline-style-or-color", warning.Details["Features"], StringComparison.Ordinal);
        Assert.DoesNotContain("double-strike", warning.Details["Features"], StringComparison.Ordinal);
        Assert.Contains("text-effects", warning.Details["Features"], StringComparison.Ordinal);
        Assert.DoesNotContain("character-metrics", warning.Details["Features"], StringComparison.Ordinal);
        Assert.Contains("style-direction-or-language", warning.Details["Features"], StringComparison.Ordinal);
        Assert.Contains("revision-metadata", warning.Details["Features"], StringComparison.Ordinal);
    }

    [Fact]
    public void RtfDocument_ToPdfDocumentResult_ReportsIncludedHiddenTextAsVisibilityFlattening() {
        RtfDocument document = RtfDocument.Create();
        document.AddParagraph().AddText("Hidden").Hidden();

        PdfCore.PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(new RtfPdfExportOptions {
            Content = RtfPdfContent.All
        });

        PdfCore.PdfConversionWarning warning = Assert.Single(result.Warnings,
            item => item.Code == "RunFormattingFlattened");
        Assert.Equal(nameof(RtfConversionAction.Flattened), warning.Details["RtfAction"]);
        Assert.Contains("hidden-visibility", warning.Details["Features"], StringComparison.Ordinal);
        Assert.Contains("Hidden", PdfCore.PdfReadDocument.Open(result.ToBytes()).ExtractText(), StringComparison.Ordinal);
    }

    [Fact]
    public void RtfDocument_ToPdfDocument_Converts_Dib_Through_Shared_Drawing() {
        RtfDocument document = RtfDocument.Create();
        document.AddImage(CreateDib24(OfficeColor.FromRgb(18, 52, 86)), options: new RtfImageOptions { Format = OfficeImageFormat.Dib });
        var options = new RtfPdfExportOptions();

        PdfCore.PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(options);
        byte[] pdf = result.ToBytes();

        Assert.NotEmpty(pdf);
        Assert.Contains(result.Warnings, warning =>
            warning.Code == "ImageConverted" &&
            warning.Severity == OfficeDiagnosticSeverity.Information &&
            warning.Details["RtfAction"] == nameof(RtfConversionAction.Substituted));
        Assert.DoesNotContain(result.Warnings, warning => warning.Code == "unsupported-image");
    }

    [Fact]
    public void RtfDocument_ToPdfDocument_Uses_Configured_Vector_Image_Converter() {
        RtfDocument document = RtfDocument.Create();
        document.AddImage(new byte[] { 1, 2, 3 }, options: new RtfImageOptions { Format = OfficeImageFormat.Emf });
        int conversionCount = 0;
        var options = new RtfPdfExportOptions {
            ImageConverter = _ => {
                conversionCount++;
                return OfficePngWriter.EncodeRgba(1, 1, new byte[] { 255, 0, 0, 255 });
            }
        };

        PdfCore.PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(options);
        byte[] pdf = result.ToBytes();

        Assert.NotEmpty(pdf);
        Assert.Equal(1, conversionCount);
        Assert.Contains(result.Warnings, warning =>
            warning.Code == "ImageConverted" &&
            warning.Severity == OfficeDiagnosticSeverity.Information &&
            warning.Details["RtfAction"] == nameof(RtfConversionAction.Substituted));
        Assert.DoesNotContain(result.Warnings, warning => warning.Code == "unsupported-image");
    }

    [Fact]
    public void RtfDocument_ToPdfDocument_Normalizes_Configured_Gif_Through_Shared_Drawing() {
        RtfDocument document = RtfDocument.Create();
        document.AddImage(new byte[] { 1, 2, 3 }, options: new RtfImageOptions { Format = OfficeImageFormat.Emf });
        var options = new RtfPdfExportOptions {
            ImageConverter = _ => Convert.FromBase64String("R0lGODlhAQABAJAAAAAAAP///ywAAAAAAQABAAACAkwBADs=")
        };

        PdfCore.PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(options);
        byte[] pdf = result.ToBytes();

        Assert.NotEmpty(pdf);
        Assert.Contains(result.Warnings, warning =>
            warning.Code == "ImageConverted" &&
            warning.Details["TargetFormat"] == "PDF raster");
        Assert.DoesNotContain(result.Warnings, warning => warning.Code == "ImageConversionFailed");
    }

    [Fact]
    public void RtfDocument_ToPdfDocument_Renders_Tables() {
        RtfDocument document = RtfDocument.Create();
        RtfTable table = document.AddTable(2, 2);
        table.Rows[0].Cells[0].AddParagraph("A1");
        table.Rows[0].Cells[1].AddParagraph("B1");
        table.Rows[1].Cells[0].AddParagraph("A2");
        table.Rows[1].Cells[1].AddParagraph("B2");

        byte[] pdf = (document.ToPdf()).ToBytes();
        string text = PdfCore.PdfDocument.Load(new System.IO.MemoryStream(pdf)).ExtractText();

        Assert.Contains("A1", text, StringComparison.Ordinal);
        Assert.Contains("B1", text, StringComparison.Ordinal);
        Assert.Contains("A2", text, StringComparison.Ordinal);
        Assert.Contains("B2", text, StringComparison.Ordinal);
    }

    [Fact]
    public void RtfDocument_ToPdfDocument_Preserves_Table_Merge_Spans() {
        RtfDocument document = RtfDocument.Create();
        RtfTable table = document.AddTable(2, 3);
        table.Rows[0].Cells[0].HorizontalMerge = RtfTableCellMerge.First;
        table.Rows[0].Cells[0].VerticalMerge = RtfTableCellMerge.First;
        table.Rows[0].Cells[0].AddParagraph("Merged");
        table.Rows[0].Cells[1].HorizontalMerge = RtfTableCellMerge.Continue;
        table.Rows[0].Cells[2].AddParagraph("TopRight");
        table.Rows[1].Cells[0].VerticalMerge = RtfTableCellMerge.Continue;
        table.Rows[1].Cells[1].HorizontalMerge = RtfTableCellMerge.Continue;
        table.Rows[1].Cells[1].VerticalMerge = RtfTableCellMerge.Continue;
        table.Rows[1].Cells[2].AddParagraph("Body");

        PdfCore.PdfDocument pdfDocument = document.ToPdf();
        PdfCore.TableBlock pdfTable = Assert.IsType<PdfCore.TableBlock>(Assert.Single(pdfDocument.Blocks));

        Assert.Equal(3, pdfTable.ColumnCount);
        Assert.Equal(2, pdfTable.Cells.Count);
        Assert.Equal(2, pdfTable.Cells[0].Count);
        Assert.Single(pdfTable.Cells[1]);
        Assert.NotNull(pdfTable.Style);
        Assert.Equal(0, pdfTable.Style!.HeaderRowCount);
        Assert.Equal(2, pdfTable.Cells[0][0].ColumnSpan);
        Assert.Equal(2, pdfTable.Cells[0][0].RowSpan);
        Assert.Equal("Merged", pdfTable.Cells[0][0].Text);
        Assert.Equal("TopRight", pdfTable.Cells[0][1].Text);
        Assert.Equal("Body", pdfTable.Cells[1][0].Text);

        string text = PdfCore.PdfReadDocument.Open(pdfDocument.ToBytes()).ExtractText();
        Assert.Contains("Merged", text, StringComparison.Ordinal);
        Assert.Contains("TopRight", text, StringComparison.Ordinal);
        Assert.Contains("Body", text, StringComparison.Ordinal);
    }

    [Fact]
    public void RtfDocument_ToPdfDocument_Preserves_Table_Cell_Formatting() {
        RtfDocument document = RtfDocument.Create();
        int rowFill = document.AddColor(230, 242, 255);
        int cellFill = document.AddColor(0, 170, 85);
        int borderBlue = document.AddColor(68, 114, 196);
        int borderGreen = document.AddColor(0, 128, 64);
        RtfTable table = document.AddTable(2, 2);

        RtfTableRow header = table.Rows[0];
        header.RepeatHeader = true;
        header.BackgroundColorIndex(rowFill);
        header.Padding(top: OfficeLength.Points(6), left: OfficeLength.Points(7), bottom: OfficeLength.Points(8), right: OfficeLength.Points(9));
        header.TopBorder.Style = RtfBorderStyle.Single;
        header.TopBorder.Width = OfficeLength.Points(0.4);
        header.TopBorder.ColorIndex = borderBlue;

        RtfTableCell styledCell = header.Cells[0];
        styledCell.AddParagraph("Styled");
        styledCell.BackgroundColorIndex(cellFill);
        styledCell.VerticalAlignment = OfficeTextVerticalAlignment.Center;
        styledCell.Padding(top: OfficeLength.Points(10), left: OfficeLength.Points(11), bottom: OfficeLength.Points(12), right: OfficeLength.Points(13));
        styledCell.TopBorder.Style = RtfBorderStyle.Single;
        styledCell.TopBorder.Width = OfficeLength.Points(0.6);
        styledCell.TopBorder.ColorIndex = borderBlue;
        styledCell.LeftBorder.Style = RtfBorderStyle.Double;
        styledCell.LeftBorder.Width = OfficeLength.Points(0.4);
        styledCell.LeftBorder.ColorIndex = borderGreen;
        styledCell.TopLeftToBottomRightBorder.Style = RtfBorderStyle.Dotted;
        styledCell.TopLeftToBottomRightBorder.Width = OfficeLength.Points(0.3);
        styledCell.TopLeftToBottomRightBorder.ColorIndex = borderBlue;
        styledCell.TopRightToBottomLeftBorder.Style = RtfBorderStyle.Dashed;
        styledCell.TopRightToBottomLeftBorder.Width = OfficeLength.Points(0.5);
        styledCell.TopRightToBottomLeftBorder.ColorIndex = borderGreen;
        header.Cells[1].AddParagraph("RowFill");

        table.Rows[1].Cells[0].AddParagraph("Bottom");
        table.Rows[1].Cells[0].VerticalAlignment = OfficeTextVerticalAlignment.Bottom;
        table.Rows[1].Cells[1].AddParagraph("Plain");

        PdfCore.PdfDocument pdfDocument = document.ToPdf();
        PdfCore.TableBlock pdfTable = Assert.IsType<PdfCore.TableBlock>(Assert.Single(pdfDocument.Blocks));
        Assert.NotNull(pdfTable.Style);
        PdfCore.PdfTableStyle style = pdfTable.Style!;

        Assert.Equal(1, style.HeaderRowCount);
        Assert.Equal(1, style.RepeatHeaderRowCount);
        Assert.NotNull(style.CellFills);
        Assert.Equal(global::OfficeIMO.OfficeColor.FromRgb(0, 170, 85), style.CellFills![(0, 0)]);
        Assert.Equal(global::OfficeIMO.OfficeColor.FromRgb(230, 242, 255), style.CellFills[(0, 1)]);
        Assert.NotNull(style.CellVerticalAlignments);
        Assert.Equal(global::OfficeIMO.OfficeTextVerticalAlignment.Center, style.CellVerticalAlignments![(0, 0)]);
        Assert.Equal(global::OfficeIMO.OfficeTextVerticalAlignment.Bottom, style.CellVerticalAlignments[(1, 0)]);
        Assert.NotNull(style.CellPaddings);
        PdfCore.PdfCellPadding padding = style.CellPaddings![(0, 0)];
        Assert.Equal(10, padding.Top?.ToPoints());
        Assert.Equal(11, padding.Left?.ToPoints());
        Assert.Equal(12, padding.Bottom?.ToPoints());
        Assert.Equal(13, padding.Right?.ToPoints());
        PdfCore.PdfCellPadding inheritedPadding = style.CellPaddings[(0, 1)];
        Assert.Equal(6, inheritedPadding.Top?.ToPoints());
        Assert.Equal(7, inheritedPadding.Left?.ToPoints());
        Assert.Equal(8, inheritedPadding.Bottom?.ToPoints());
        Assert.Equal(9, inheritedPadding.Right?.ToPoints());

        Assert.NotNull(style.CellBorders);
        PdfCore.PdfCellBorder styledBorder = style.CellBorders![(0, 0)];
        Assert.True(styledBorder.Top);
        Assert.True(styledBorder.Left);
        Assert.True(styledBorder.DiagonalDown);
        Assert.True(styledBorder.DiagonalUp);
        Assert.Equal(0.6, styledBorder.TopBorder!.Width.ToPoints(), 6);
        Assert.Equal(PdfCore.PdfCellBorderLineStyle.TwoLine, styledBorder.LeftBorder!.LineStyle);
        Assert.Equal(OfficeIMO.Drawing.OfficeStrokeDashStyle.Dot, styledBorder.DiagonalDownBorder!.DashStyle);
        Assert.Equal(OfficeIMO.Drawing.OfficeStrokeDashStyle.Dash, styledBorder.DiagonalUpBorder!.DashStyle);
        PdfCore.PdfCellBorder rowBorder = style.CellBorders[(0, 1)];
        Assert.True(rowBorder.Top);
        Assert.Equal(0.4, rowBorder.TopBorder!.Width.ToPoints(), 6);
        Assert.Equal(global::OfficeIMO.OfficeColor.FromRgb(68, 114, 196), rowBorder.TopBorder.Color);

        string text = PdfCore.PdfReadDocument.Open(pdfDocument.ToBytes()).ExtractText();
        Assert.Contains("Styled", text, StringComparison.Ordinal);
        Assert.Contains("RowFill", text, StringComparison.Ordinal);
        Assert.Contains("Bottom", text, StringComparison.Ordinal);
        Assert.Contains("Plain", text, StringComparison.Ordinal);
    }

    [Fact]
    public void RtfDocument_ToPdfDocument_Renders_Section_Blocks_And_Breaks() {
        RtfDocument document = RtfDocument.Create();
        RtfSection first = document.AddSection();
        first.AddParagraph("First section");
        RtfSection second = document.AddSection(RtfSectionBreakKind.NextPage);
        second.AddParagraph("Second section");
        RtfSection continuous = document.AddSection(RtfSectionBreakKind.Continuous);
        continuous.AddParagraph("Continuous section");

        byte[] pdf = (document.ToPdf()).ToBytes();
        PdfCore.PdfDocument read = PdfCore.PdfDocument.Load(new System.IO.MemoryStream(pdf));

        Assert.Equal(2, read.Pages.Count);
        Assert.Contains("First section", read.Pages[0].ExtractText(), StringComparison.Ordinal);
        Assert.DoesNotContain("Second section", read.Pages[0].ExtractText(), StringComparison.Ordinal);
        Assert.Contains("Second section", read.Pages[1].ExtractText(), StringComparison.Ordinal);
        Assert.Contains("Continuous section", read.Pages[1].ExtractText(), StringComparison.Ordinal);
    }

    [Fact]
    public void RtfString_ToPdfDocument_Renders_Parsed_Section_Breaks() {
        const string rtf = @"{\rtf1\ansi\sectd\sbkpage\pard Parsed first\par\sect\sectd\sbkpage\pard Parsed second\par}";

        byte[] pdf = (ParseRtf(rtf).ToPdf()).ToBytes();
        PdfCore.PdfDocument read = PdfCore.PdfDocument.Load(new System.IO.MemoryStream(pdf));

        Assert.Equal(2, read.Pages.Count);
        Assert.Contains("Parsed first", read.Pages[0].ExtractText(), StringComparison.Ordinal);
        Assert.Contains("Parsed second", read.Pages[1].ExtractText(), StringComparison.Ordinal);
    }

    [Fact]
    public void RtfDocument_ToPdfDocument_Applies_Section_PageSetup_To_Pdf_Pages() {
        RtfDocument document = RtfDocument.Create();
        document.PageSetup.PaperSize(OfficeLength.Points(612), OfficeLength.Points(792));
        document.PageSetup.Margins(left: OfficeLength.Points(72), right: OfficeLength.Points(72), top: OfficeLength.Points(72), bottom: OfficeLength.Points(72));

        RtfSection first = document.AddSection();
        first.PageSetup.PaperSize(OfficeLength.Points(240), OfficeLength.Points(320));
        first.PageSetup.Margins(left: OfficeLength.Points(36), top: OfficeLength.Points(36));
        first.AddParagraph("Small first section");

        RtfSection second = document.AddSection(RtfSectionBreakKind.NextPage);
        second.PageSetup.PaperSize(OfficeLength.Points(240), OfficeLength.Points(420));
        second.PageSetup.Landscape();
        second.PageSetup.Margins(left: OfficeLength.Points(144), right: OfficeLength.Points(36), top: OfficeLength.Points(36), bottom: OfficeLength.Points(36));
        second.AddParagraph("Landscape second section");

        RtfSection continuous = document.AddSection(RtfSectionBreakKind.Continuous);
        continuous.AddParagraph("Continuous after landscape");

        byte[] pdf = (document.ToPdf()).ToBytes();
        PdfCore.PdfDocumentInfo info = PdfCore.PdfInspector.Inspect(pdf);
        PdfCore.PdfDocument read = PdfCore.PdfDocument.Load(new System.IO.MemoryStream(pdf));

        Assert.Equal(2, info.PageCount);
        Assert.Equal(240, info.Pages[0].Width, 1);
        Assert.Equal(320, info.Pages[0].Height, 1);
        Assert.Equal(420, info.Pages[1].Width, 1);
        Assert.Equal(240, info.Pages[1].Height, 1);
        Assert.Contains("Small first section", read.Pages[0].ExtractText(), StringComparison.Ordinal);
        Assert.Contains("Landscape second section", read.Pages[1].ExtractText(), StringComparison.Ordinal);
        Assert.Contains("Continuous after landscape", read.Pages[1].ExtractText(), StringComparison.Ordinal);
    }

    [Fact]
    public void RtfString_ToPdfDocument_Applies_Parsed_Section_PageSetup() {
        const string rtf = @"{\rtf1\ansi\sectd\sbkpage\pgwsxn4800\pghsxn6400\pard Parsed small\par\sect\sectd\sbkpage\pgwsxn4800\pghsxn8400\lndscpsxn\pard Parsed landscape\par}";

        byte[] pdf = (ParseRtf(rtf).ToPdf()).ToBytes();
        PdfCore.PdfDocumentInfo info = PdfCore.PdfInspector.Inspect(pdf);

        Assert.Equal(2, info.PageCount);
        Assert.Equal(240, info.Pages[0].Width, 1);
        Assert.Equal(320, info.Pages[0].Height, 1);
        Assert.Equal(420, info.Pages[1].Width, 1);
        Assert.Equal(240, info.Pages[1].Height, 1);
    }

    [Fact]
    public void RtfDocument_ToPdfDocument_Renders_Document_Page_Border() {
        RtfDocument document = RtfDocument.Create();
        document.PageSetup.PaperSize(OfficeLength.Points(240), OfficeLength.Points(320));
        int red = document.AddColor(255, 0, 0);
        document.PageSetup.PageBorders.Top.Style(RtfPageBorderStyle.Single).Width(OfficeLength.Points(2)).Space(OfficeLength.Points(24)).Color(document.ResolveColor(red));
        document.AddParagraph("Bordered document");

        byte[] pdf = (document.ToPdf(new RtfPdfExportOptions {
            PdfOptions = new PdfCore.PdfCreateOptions { CompressContentStreams = false }
        })).ToBytes();
        string content = ExtractPdfContentStreams(pdf);

        Assert.Contains("1 0 0 RG", content, StringComparison.Ordinal);
        Assert.Contains("2 w", content, StringComparison.Ordinal);
        Assert.Contains("24 24 192 272 re", content, StringComparison.Ordinal);
    }

    [Fact]
    public void RtfDocument_ToPdfDocument_Renders_Section_Page_Border_Override() {
        RtfDocument document = RtfDocument.Create();
        document.PageSetup.PaperSize(OfficeLength.Points(240), OfficeLength.Points(320));
        int red = document.AddColor(255, 0, 0);
        int blue = document.AddColor(0, 0, 255);
        document.PageSetup.PageBorders.Top.Style(RtfPageBorderStyle.Single).Width(OfficeLength.Points(2)).Space(OfficeLength.Points(24)).Color(document.ResolveColor(red));

        RtfSection first = document.AddSection();
        first.AddParagraph("First border section");

        RtfSection second = document.AddSection(RtfSectionBreakKind.NextPage);
        second.PageSetup.PaperSize(OfficeLength.Points(240), OfficeLength.Points(320));
        second.PageSetup.PageBorders.Left.Style(RtfPageBorderStyle.Dotted).Width(OfficeLength.Points(1)).Space(OfficeLength.Points(12)).Color(document.ResolveColor(blue));
        second.AddParagraph("Second border section");

        byte[] pdf = (document.ToPdf(new RtfPdfExportOptions {
            PdfOptions = new PdfCore.PdfCreateOptions { CompressContentStreams = false }
        })).ToBytes();
        string content = ExtractPdfContentStreams(pdf);

        Assert.Contains("1 0 0 RG", content, StringComparison.Ordinal);
        Assert.Contains("24 24 192 272 re", content, StringComparison.Ordinal);
        Assert.Contains("0 0 1 RG", content, StringComparison.Ordinal);
        Assert.Contains("1 w", content, StringComparison.Ordinal);
        Assert.Contains("12 12 216 296 re", content, StringComparison.Ordinal);
    }

    [Fact]
    public void RtfString_ToPdfDocument_Renders_Paragraph_Indentation_And_Spacing() {
        const string rtf = @"{\rtf1\ansi\paperw12240\paperh15840\margl720\margr720\margt720\margb720\pard Plain\par\pard\li1440\ri720\fi720\sb720\sa0 Indented\par}";

        byte[] pdf = (ParseRtf(rtf).ToPdf()).ToBytes();
        using PdfPigDocument read = PdfPigDocument.Open(pdf);
        var words = read.GetPage(1).GetWords().ToList();
        var plain = Assert.Single(words, word => word.Text == "Plain");
        var indented = Assert.Single(words, word => word.Text == "Indented");

        Assert.True(indented.BoundingBox.Left > plain.BoundingBox.Left + 90D, $"Expected RTF left and first-line indents to move PDF text right. Plain={plain.BoundingBox.Left}; Indented={indented.BoundingBox.Left}.");
        Assert.True(plain.BoundingBox.Bottom > indented.BoundingBox.Bottom + 40D, $"Expected RTF spacing-before to increase the vertical gap between paragraphs. Plain={plain.BoundingBox.Bottom}; Indented={indented.BoundingBox.Bottom}.");
    }

    [Fact]
    public void RtfString_ToPdfDocument_Renders_Explicit_Tab_Stop_Alignment_And_Leader() {
        const string rtf = @"{\rtf1\ansi\paperw12240\paperh15840\margl720\margr720\margt720\margb720\pard\tqr\tldot\tx3600 Name\tab 12.34\par}";

        byte[] pdf = (ParseRtf(rtf).ToPdf()).ToBytes();
        using PdfPigDocument read = PdfPigDocument.Open(pdf);
        var letters = read.GetPage(1).Letters.OrderBy(letter => letter.StartBaseLine.X).ToList();
        var label = FindTextBounds(letters, "Name");
        var amount = FindTextBounds(letters, "12.34");
        double expectedRight = 36D + 180D;

        Assert.True(amount.Left > label.Right, $"Expected tabbed amount to render after label. LabelRight={label.Right}; AmountLeft={amount.Left}.");
        Assert.InRange(amount.Right, expectedRight - 10D, expectedRight + 10D);
        Assert.True(
            letters.Count(letter => letter.Value == "." && letter.StartBaseLine.X > label.Right && letter.EndBaseLine.X < amount.Left) >= 3,
            "Expected at least three visible dot-leader glyphs between the label and amount.");

        static (double Left, double Right) FindTextBounds(IReadOnlyList<UglyToad.PdfPig.Content.Letter> letters, string text) {
            for (int index = 0; index <= letters.Count - text.Length; index++) {
                string candidate = string.Concat(letters.Skip(index).Take(text.Length).Select(letter => letter.Value));
                if (!string.Equals(candidate, text, StringComparison.Ordinal)) {
                    continue;
                }

                var matched = letters.Skip(index).Take(text.Length).ToList();
                return (matched.Min(letter => letter.StartBaseLine.X), matched.Max(letter => letter.EndBaseLine.X));
            }

            throw new Xunit.Sdk.XunitException("Expected text '" + text + "' in PDF letters. Text=" + string.Concat(letters.Select(letter => letter.Value)));
        }
    }

    [Fact]
    public void RtfDocument_ToPdfDocument_Renders_Paragraph_Line_Spacing() {
        RtfDocument document = RtfDocument.Create();
        document.PageSetup.PaperSize(OfficeLength.Points(612), OfficeLength.Points(792));
        document.PageSetup.Margins(left: OfficeLength.Points(36), right: OfficeLength.Points(36), top: OfficeLength.Points(36), bottom: OfficeLength.Points(36));
        RtfParagraph paragraph = document.AddParagraph();
        paragraph.LineSpacing(RtfLineSpacing.Multiple(2));
        paragraph.AddText("LineOne");
        paragraph.AddLineBreak();
        paragraph.AddText("LineTwo");

        byte[] pdf = (document.ToPdf()).ToBytes();
        using PdfPigDocument read = PdfPigDocument.Open(pdf);
        var words = read.GetPage(1).GetWords().ToList();
        var lineOne = Assert.Single(words, word => word.Text == "LineOne");
        var lineTwo = Assert.Single(words, word => word.Text == "LineTwo");

        double lineGap = lineOne.BoundingBox.Bottom - lineTwo.BoundingBox.Bottom;
        Assert.True(lineGap > 20D, $"Expected RTF double line spacing to increase line advance in PDF output. Gap={lineGap}.");
    }

    [Fact]
    public void RtfDocument_ToPdfDocument_Renders_Explicit_ListText_Markers() {
        RtfDocument document = RtfDocument.Create();
        document.AddParagraph("Item").List(listId: 3, level: 0, kind: RtfListKind.Decimal).ListText("7.\t");
        document.AddParagraph("Next").List(listId: 3, level: 0, kind: RtfListKind.Decimal);

        byte[] pdf = (document.ToPdf()).ToBytes();
        string text = PdfCore.PdfDocument.Load(new System.IO.MemoryStream(pdf)).ExtractText();

        Assert.Contains("7.", text, StringComparison.Ordinal);
        Assert.Contains("8.", text, StringComparison.Ordinal);
        Assert.Contains("Item", text, StringComparison.Ordinal);
        Assert.Contains("Next", text, StringComparison.Ordinal);
    }

    [Fact]
    public void RtfDocument_ToPdfDocument_Generates_Semantic_List_Markers() {
        RtfDocument document = RtfDocument.Create();
        document.AddParagraph("First").List(listId: 9, level: 0, kind: RtfListKind.Decimal);
        document.AddParagraph("Second").List(listId: 9, level: 0, kind: RtfListKind.Decimal);
        document.AddParagraph("Bullet").List(listId: 10, level: 0, kind: RtfListKind.Bullet);

        byte[] pdf = (document.ToPdf()).ToBytes();
        string text = PdfCore.PdfDocument.Load(new System.IO.MemoryStream(pdf)).ExtractText();

        Assert.Contains("1.", text, StringComparison.Ordinal);
        Assert.Contains("2.", text, StringComparison.Ordinal);
        Assert.Contains("\u2022", text, StringComparison.Ordinal);
        Assert.Contains("First", text, StringComparison.Ordinal);
        Assert.Contains("Second", text, StringComparison.Ordinal);
        Assert.Contains("Bullet", text, StringComparison.Ordinal);
    }

    [Fact]
    public void RtfDocument_ToPdfDocument_Renders_Notes_And_Can_Skip_Note_Bodies() {
        RtfDocument document = RtfDocument.Create();
        RtfParagraph paragraph = document.AddParagraph();
        paragraph.AddText("Body ");
        paragraph.AddFootnote("1", "Footnote body");
        paragraph.AddText(" and ");
        paragraph.AddEndnote("2", "Endnote body");
        RtfRun annotationRun = paragraph.AddAnnotation("3", "Annotation body");
        annotationRun.Note!.Author = "Alice";

        string defaultText = PdfCore.PdfReadDocument.Open((document.ToPdf()).ToBytes()).ExtractText();
        string skippedText = PdfCore.PdfReadDocument.Open((document.ToPdf(new RtfPdfExportOptions {
            Content = RtfPdfContent.Default & ~RtfPdfContent.Notes
        })).ToBytes()).ExtractText();

        Assert.Contains("Body", defaultText, StringComparison.Ordinal);
        Assert.Contains("Footnote 1:", defaultText, StringComparison.Ordinal);
        Assert.Contains("Footnote body", defaultText, StringComparison.Ordinal);
        Assert.Contains("Endnote 2:", defaultText, StringComparison.Ordinal);
        Assert.Contains("Endnote body", defaultText, StringComparison.Ordinal);
        Assert.Contains("Annotation 3 (Alice):", defaultText, StringComparison.Ordinal);
        Assert.Contains("Annotation body", defaultText, StringComparison.Ordinal);
        Assert.DoesNotContain("Footnote body", skippedText, StringComparison.Ordinal);
        Assert.DoesNotContain("Endnote body", skippedText, StringComparison.Ordinal);
        Assert.DoesNotContain("Annotation body", skippedText, StringComparison.Ordinal);
    }

    [Fact]
    public void RtfDocument_ToPdfDocument_Renders_Default_Header_And_Footer_Text() {
        RtfDocument document = RtfDocument.Create();
        document.AddHeader().AddParagraph("Default header");
        document.AddFooter().AddParagraph("Default footer");
        document.AddParagraph("Body");

        byte[] pdf = (document.ToPdf()).ToBytes();
        string text = PdfCore.PdfReadDocument.Open(pdf,
            new PdfCore.PdfLoadOptions { IncludeArtifactText = true }).ExtractText();

        Assert.Contains("Default header", text, StringComparison.Ordinal);
        Assert.Contains("Default footer", text, StringComparison.Ordinal);
        Assert.Contains("Body", text, StringComparison.Ordinal);
    }

    [Fact]
    public void RtfDocument_ToPdfDocument_Renders_First_And_Even_HeaderFooter_Variants() {
        RtfDocument document = RtfDocument.Create();
        document.Settings.DifferentOddAndEvenPages = true;
        document.PageSetup.DifferentFirstPageHeaderFooter();
        document.AddHeader(RtfHeaderFooterKind.RightHeader).AddParagraph("Odd header");
        document.AddHeader(RtfHeaderFooterKind.LeftHeader).AddParagraph("Even header");
        document.AddHeader(RtfHeaderFooterKind.FirstHeader).AddParagraph("First header");
        document.AddFooter(RtfHeaderFooterKind.RightFooter).AddParagraph("Odd footer");
        document.AddFooter(RtfHeaderFooterKind.LeftFooter).AddParagraph("Even footer");
        document.AddFooter(RtfHeaderFooterKind.FirstFooter).AddParagraph("First footer");

        RtfParagraph first = document.AddParagraph("First page");
        first.AddPageBreak();
        RtfParagraph second = document.AddParagraph("Second page");
        second.AddPageBreak();
        document.AddParagraph("Third page");

        byte[] pdf = (document.ToPdf()).ToBytes();
        PdfCore.PdfReadDocument read = PdfCore.PdfReadDocument.Open(pdf,
            new PdfCore.PdfLoadOptions { IncludeArtifactText = true });

        Assert.Equal(3, read.Pages.Count);
        Assert.Contains("First header", read.Pages[0].ExtractText(), StringComparison.Ordinal);
        Assert.Contains("First footer", read.Pages[0].ExtractText(), StringComparison.Ordinal);
        Assert.Contains("Even header", read.Pages[1].ExtractText(), StringComparison.Ordinal);
        Assert.Contains("Even footer", read.Pages[1].ExtractText(), StringComparison.Ordinal);
        Assert.Contains("Odd header", read.Pages[2].ExtractText(), StringComparison.Ordinal);
        Assert.Contains("Odd footer", read.Pages[2].ExtractText(), StringComparison.Ordinal);
    }

    [Fact]
    public void RtfDocument_ToPdfDocument_Can_Skip_HeaderFooter_Text() {
        RtfDocument document = RtfDocument.Create();
        document.AddHeader().AddParagraph("Hidden header");
        document.AddFooter().AddParagraph("Hidden footer");
        document.AddParagraph("Visible body");

        byte[] pdf = (document.ToPdf(new RtfPdfExportOptions {
            Content = RtfPdfContent.Default & ~RtfPdfContent.HeaderFooters
        })).ToBytes();
        string text = PdfCore.PdfReadDocument.Open(pdf,
            new PdfCore.PdfLoadOptions { IncludeArtifactText = true }).ExtractText();

        Assert.Contains("Visible body", text, StringComparison.Ordinal);
        Assert.DoesNotContain("Hidden header", text, StringComparison.Ordinal);
        Assert.DoesNotContain("Hidden footer", text, StringComparison.Ordinal);
    }

    [Fact]
    public void RtfDocument_ToPdfDocument_Reports_Object_And_Shape_Text_Fallback() {
        RtfDocument document = RtfDocument.Create();
        RtfObject rtfObject = document.AddObject(RtfObjectKind.Embedded, new byte[] { 1, 2 });
        rtfObject.Result.AddText("Object result");
        document.AddShape().AddTextBoxParagraph("Shape result");
        var options = new RtfPdfExportOptions();

        PdfCore.PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(options);
        byte[] pdf = result.ToBytes();
        string text = PdfCore.PdfDocument.Load(new System.IO.MemoryStream(pdf)).ExtractText();

        Assert.Contains("Object result", text, StringComparison.Ordinal);
        Assert.Contains("Shape result", text, StringComparison.Ordinal);
        Assert.Contains(result.Warnings, warning => warning.Code == "ObjectFlattened" && warning.Details["RtfAction"] == nameof(RtfConversionAction.Flattened));
        Assert.Contains(result.Warnings, warning => warning.Code == "ShapeFlattened" && warning.Details["RtfAction"] == nameof(RtfConversionAction.Flattened));
    }

    private static RtfDocument ParseRtf(string rtf) => RtfDocument.Parse(rtf);

    private static string ExtractPdfContentStreams(byte[] pdf) {
        string raw = Encoding.GetEncoding("ISO-8859-1").GetString(pdf);
        StringBuilder streams = new StringBuilder();
        int searchIndex = 0;
        while (true) {
            int streamStart = raw.IndexOf("stream", searchIndex, StringComparison.Ordinal);
            if (streamStart < 0) {
                return streams.ToString();
            }

            int dataStart = GetPdfStreamDataStart(raw, streamStart + "stream".Length);
            int dataEnd = raw.IndexOf("endstream", dataStart, StringComparison.Ordinal);
            if (dataEnd < 0) {
                return streams.ToString();
            }

            string streamData = raw.Substring(dataStart, dataEnd - dataStart);
            if (!TryInflatePdfStream(streamData, out string inflated)) {
                inflated = streamData;
            }

            streams.AppendLine(inflated);
            searchIndex = dataEnd + "endstream".Length;
        }
    }

    private static byte[] CreateDib24(OfficeColor color) {
        byte[] dib = new byte[44];
        WriteInt32LittleEndian(dib, 0, 40);
        WriteInt32LittleEndian(dib, 4, 1);
        WriteInt32LittleEndian(dib, 8, 1);
        dib[12] = 1;
        dib[14] = 24;
        WriteInt32LittleEndian(dib, 20, 4);
        dib[40] = color.B;
        dib[41] = color.G;
        dib[42] = color.R;
        return dib;
    }

    private static void WriteInt32LittleEndian(byte[] bytes, int offset, int value) {
        bytes[offset] = (byte)value;
        bytes[offset + 1] = (byte)(value >> 8);
        bytes[offset + 2] = (byte)(value >> 16);
        bytes[offset + 3] = (byte)(value >> 24);
    }

    private static int GetPdfStreamDataStart(string raw, int index) {
        if (index < raw.Length && raw[index] == '\r' && index + 1 < raw.Length && raw[index + 1] == '\n') {
            return index + 2;
        }

        if (index < raw.Length && raw[index] == '\n') {
            return index + 1;
        }

        return index;
    }

    private static bool TryInflatePdfStream(string streamData, out string content) {
        byte[] compressed = Encoding.GetEncoding("ISO-8859-1").GetBytes(streamData);
        try {
            using MemoryStream input = new MemoryStream(compressed);
            using System.IO.Compression.DeflateStream deflate = new System.IO.Compression.DeflateStream(input, System.IO.Compression.CompressionMode.Decompress);
            using StreamReader reader = new StreamReader(deflate, Encoding.GetEncoding("ISO-8859-1"));
            content = reader.ReadToEnd();
            return !string.IsNullOrEmpty(content);
        } catch (InvalidDataException) {
            content = string.Empty;
            return false;
        }
    }
}
