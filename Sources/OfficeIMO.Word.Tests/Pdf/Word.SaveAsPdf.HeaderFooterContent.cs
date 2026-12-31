using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using System.Text;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;
using PdfCore = OfficeIMO.Pdf;
using OfficeIMO.Drawing;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void SaveAsPdf_HidesCrossParagraphInstructionsAndHeaderLinkFieldCode() {
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfCrossParagraphAndHeaderFieldVisibility.pdf");
        using WordDocument document = WordDocument.Create();
        _ = document.PageSetup.Header;
        WordHeader header = RequireSectionHeader(document, 0, HeaderFooterValues.Default);
        WordParagraph headerParagraph = header.AddParagraph("Header ");
        WordParagraph linked = headerParagraph.AddHyperlink("Original", new Uri("https://example.com/")).Paragraph;
        linked.Edit(p => {
            Hyperlink hyperlink = p.Elements<Hyperlink>().Single();
            hyperlink.RemoveAllChildren();
            hyperlink.Append(
                new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }, new Text("Hidden header")),
                new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }),
                new Run(new Text("Visible header")),
                new Run(new FieldChar { FieldCharType = FieldCharValues.End }));
        });

        WordParagraph start = document.AddParagraph("Start ");
        start.Edit(p => p.Append(new Run(new FieldChar { FieldCharType = FieldCharValues.Begin })));
        document.AddParagraph("Hidden body instruction");
        WordParagraph result = document.AddParagraph("Result ");
        result.Edit(p => p.Append(new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }),
            new Run(new Text("Visible body")),
            new Run(new FieldChar { FieldCharType = FieldCharValues.End })));

        document.SaveAsPdf(pdfPath, new WordPdfExportOptions { IncludePageNumbers = false });

        string pdfText = PdfCore.PdfReadDocument.Open(pdfPath,
            new PdfCore.PdfLoadOptions { IncludeArtifactText = true }).ExtractText();
        Assert.DoesNotContain("Hidden header", pdfText, StringComparison.Ordinal);
        Assert.DoesNotContain("Hidden body instruction", pdfText, StringComparison.Ordinal);
        Assert.Contains("Visible header", pdfText, StringComparison.Ordinal);
        Assert.Contains("Visible body", pdfText, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Preserves_Wide_HeaderFooter_Paragraphs_Without_Backup_Zone_Diagnostics() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeWideHeaderFooterZones.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeWideHeaderFooterZones.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            _ = document.PageSetup.Header;
            WordHeader header = RequireSectionHeader(document, 0, HeaderFooterValues.Default);
            header.AddParagraph("LeftHeaderOverflowMarker");
            WordParagraph centeredHeader = header.AddParagraph("CenterHeaderOverflowMarker");
            centeredHeader.Alignment = OfficeAlignment.Center;
            WordParagraph rightHeader = header.AddParagraph("RightHeaderOverflowMarker");
            rightHeader.Alignment = OfficeAlignment.Right;

            WordFooter footer = RequireSectionFooter(document, 0, HeaderFooterValues.Default);
            footer.AddParagraph("LeftFooterOverflowMarker");
            WordParagraph centeredFooter = footer.AddParagraph("CenterFooterOverflowMarker");
            centeredFooter.Alignment = OfficeAlignment.Center;
            WordParagraph rightFooter = footer.AddParagraph("RightFooterOverflowMarker");
            rightFooter.Alignment = OfficeAlignment.Right;

            document.AddParagraph("Wide header footer body");
            document.Save();

            PdfCore.PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(new WordPdfExportOptions {
                IncludePageNumbers = false,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(260),OfficeIMO.OfficeLength.Points(300)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(72))
            });
            result.Save(pdfPath);

            // Rich stories retain these source paragraphs on distinct baselines;
            // their unpainted backup zones must not report same-line overlap.
            Assert.DoesNotContain(result.Warnings, warning =>
                warning.Code == "header-footer-content-overflow" || warning.Code == "header-footer-zone-overlap");
            Assert.DoesNotContain(result.Warnings, warning => warning.Code == "header-footer-page-bounds-clipped");
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        var pages = pdf.GetPages().ToArray();
        string[] bodyWords = { "Wide", "header", "footer", "body" };
        Assert.NotEmpty(pages);
        foreach (var page in pages) {
            Assert.All(page.Letters, letter => {
                Assert.InRange(letter.BoundingBox.Left, 0D, page.Width);
                Assert.InRange(letter.BoundingBox.Right, 0D, page.Width);
                Assert.InRange(letter.BoundingBox.Bottom, 0D, page.Height);
                Assert.InRange(letter.BoundingBox.Top, 0D, page.Height);
            });
            var words = page.GetWords().ToArray();
            foreach (string[] paragraphStarts in new[] {
                new[] { "LeftHeader", "CenterHeader", "RightHeader" },
                new[] { "LeftFooter", "CenterFooter", "RightFooter" }
            }) {
                double[] baselines = paragraphStarts.Select(prefix =>
                    Assert.Single(words, word => word.Text.StartsWith(prefix, StringComparison.Ordinal))
                        .Letters[0].StartBaseLine.Y).ToArray();
                Assert.True(baselines[0] > baselines[1] && baselines[1] > baselines[2]);
            }
            string text = page.Text;
            Assert.Contains("LeftHeaderOverflowMarker", text, StringComparison.Ordinal);
            Assert.Contains("CenterHeaderOverflowMarker", text, StringComparison.Ordinal);
            Assert.Contains("RightHeaderOverflowMarker", text, StringComparison.Ordinal);
            Assert.Contains("LeftFooterOverflowMarker", text, StringComparison.Ordinal);
            Assert.Contains("CenterFooterOverflowMarker", text, StringComparison.Ordinal);
            Assert.Contains("RightFooterOverflowMarker", text, StringComparison.Ordinal);
            // Available fonts can change wrapping, but must not produce a page
            // containing only repeated running content.
            Assert.Contains(words, word => bodyWords.Contains(word.Text, StringComparer.Ordinal));
        }
        Assert.Equal(bodyWords, pages
            .SelectMany(page => page.GetWords()).Select(word => word.Text)
            .Where(word => bodyWords.Contains(word, StringComparer.Ordinal)).ToArray());
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Records_Warnings_For_Unsupported_HeaderFooter_Content() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeHeaderFooterWarnings.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeHeaderFooterWarnings.pdf");
        var options = new WordPdfExportOptions {
            IncludePageNumbers = false
        };
        using (WordDocument document = WordDocument.Create(docPath)) {
            _ = document.PageSetup.Header;
            WordHeader header = RequireSectionHeader(document, 0, HeaderFooterValues.Default);
            header.AddParagraph("Native warning header text");
            header.AddParagraph().AddTextBox(string.Empty, new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });

            WordTable footerTable = RequireSectionFooter(document, 0, HeaderFooterValues.Default).AddTable(1, 1, WordTableStyle.TableNormal);
            footerTable.Rows[0].Cells[0].Paragraphs[0].AddTextBox(string.Empty, new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });

            document.AddParagraph("Native warning body text");
            document.Save();
            PdfCore.PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(options);
            result.Save(pdfPath);

            Assert.Contains(result.Warnings, warning =>
                warning.Code == "native-header-footer-text-box-unsupported" &&
                warning.Source == "default header");
            Assert.Contains(result.Warnings, warning =>
                warning.Code == "native-header-footer-text-box-unsupported" &&
                warning.Source == "default footer table");
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        string text = pdf.GetPage(1).Text;
        Assert.Contains("Native warning header text", text);
        Assert.Contains("Native warning body text", text);
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Omits_Hidden_HeaderFooter_Text_Runs() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeHiddenHeaderFooterText.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeHiddenHeaderFooterText.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            _ = document.PageSetup.Header;
            WordParagraph headerParagraph = RequireSectionHeader(document, 0, HeaderFooterValues.Default).AddParagraph();
            headerParagraph.AddText("VisibleHeaderStart");
            WordParagraph hiddenHeader = headerParagraph.AddText("HiddenHeaderRun");
            hiddenHeader.EditRun(run => (run.RunProperties ??= new RunProperties()).Vanish = new Vanish());
            headerParagraph.AddText("VisibleHeaderEnd");

            WordFooter footer = RequireSectionFooter(document, 0, HeaderFooterValues.Default);
            WordParagraph hiddenFooter = footer.AddParagraph("HiddenFooterOnly");
            hiddenFooter.EditRun(run => (run.RunProperties ??= new RunProperties()).Vanish = new Vanish());
            footer.AddParagraph("VisibleFooterAfterHidden");

            document.AddParagraph("Hidden header footer body");
            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false
            });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        string text = pdf.GetPage(1).Text;
        Assert.Contains("VisibleHeaderStart", text);
        Assert.Contains("VisibleHeaderEnd", text);
        Assert.Contains("VisibleFooterAfterHidden", text);
        Assert.Contains("Hidden header footer body", text);
        Assert.DoesNotContain("HiddenHeaderRun", text);
        Assert.DoesNotContain("HiddenFooterOnly", text);
    }

    [Fact]
    public void SaveAsPdf_HeaderFieldInstructionAcrossParagraphsDoesNotEmitSimpleFieldToken() {
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfHeaderCrossParagraphField.pdf");
        using (WordDocument document = WordDocument.Create()) {
            _ = document.PageSetup.Header;
            WordHeader header = RequireSectionHeader(document, 0, HeaderFooterValues.Default);
            header.AddParagraph().Edit(p => p.Append(new Run(new FieldChar { FieldCharType = FieldCharValues.Begin })));
            WordParagraph continuation = header.AddParagraph();
            continuation.Edit(p => p.Append(
                new Run(new Text("Hidden instruction")),
                new SimpleField(new Run(new Text("1"))) { Instruction = " PAGE " },
                new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }),
                new Run(new Text("Visible header")),
                new Run(new FieldChar { FieldCharType = FieldCharValues.End })));
            document.AddParagraph("Body text");
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions { IncludePageNumbers = false });
        }

        string text = PdfCore.PdfReadDocument.Open(pdfPath,
            new PdfCore.PdfLoadOptions { IncludeArtifactText = true }).ExtractText();
        Assert.Contains("Visible header", text);
        Assert.DoesNotContain("Hidden instruction", text);
        Assert.DoesNotContain("1Visible header", text);
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Renders_Caps_HeaderFooter_Text_Runs() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeCapsHeaderFooterText.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeCapsHeaderFooterText.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            _ = document.PageSetup.Header;
            WordParagraph headerParagraph = RequireSectionHeader(document, 0, HeaderFooterValues.Default).AddParagraph();
            headerParagraph.AddText("headerBeforeCaps ");
            WordParagraph headerCaps = headerParagraph.AddText("capsHeaderRun");
            headerCaps.EditRun(run => (run.RunProperties ??= new RunProperties()).Caps = new Caps());

            WordParagraph footerParagraph = RequireSectionFooter(document, 0, HeaderFooterValues.Default).AddParagraph();
            WordParagraph footerCaps = footerParagraph.AddText("capsFooterRun");
            footerCaps.EditRun(run => (run.RunProperties ??= new RunProperties()).Caps = new Caps());

            document.AddParagraph("Caps header footer body");
            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false
            });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        string text = pdf.GetPage(1).Text;
        Assert.Contains("headerBeforeCaps", text);
        Assert.Contains("CAPSHEADERRUN", text);
        Assert.Contains("CAPSFOOTERRUN", text);
        Assert.Contains("Caps header footer body", text);
        Assert.DoesNotContain("capsHeaderRun", text);
        Assert.DoesNotContain("capsFooterRun", text);
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Normalizes_Gif_HeaderFooter_Images() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeGifHeaderImage.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeGifHeaderImage.pdf");
        string imagePath = Path.Combine(_directoryWithImages, "EvotecLogo.png");
        var options = new WordPdfExportOptions {
            IncludePageNumbers = false
        };

        using (WordDocument document = WordDocument.Create(docPath)) {
            _ = document.PageSetup.Header;
            RequireSectionHeader(document, 0, HeaderFooterValues.Default).AddParagraph().AddImage(imagePath, OfficeIMO.OfficeLength.Pixels(32), OfficeIMO.OfficeLength.Pixels(32));
            document.AddParagraph("Native GIF header image body");
            document.Save();
        }

        ReplaceFirstHeaderImagePartWithGif(docPath);

        using (WordDocument document = WordDocument.Load(docPath)) {
            PdfCore.PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(options);
            result.Save(pdfPath);
            Assert.DoesNotContain(result.Warnings, warning => warning.Code == "NativeHeaderFooterImageUnsupported");
        }
        Assert.True(File.Exists(pdfPath));
        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        Assert.Contains("Native GIF header image body", pdf.GetPage(1).Text);
        Assert.NotEmpty(PdfCore.PdfDocument.Load(pdfPath).Images.GetPlacements());
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Maps_HeaderFooter_TextBoxes() {
        OfficeIMO.Pdf.PdfConversionReport conversionReport;
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeHeaderFooterTextBoxes.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeHeaderFooterTextBoxes.pdf");
        var options = new WordPdfExportOptions {
            IncludePageNumbers = false
        };

        using (WordDocument document = WordDocument.Create(docPath)) {
            _ = document.PageSetup.Header;
            WordTextBox headerTextBox = RequireSectionHeader(document, 0, HeaderFooterValues.Default).AddTextBox("Native header text box");
            headerTextBox.HorizontalAlignment = WordHorizontalPlacement.Center;

            WordParagraph footerParagraph = RequireSectionFooter(document, 0, HeaderFooterValues.Default).AddParagraph();
            WordTextBox footerTextBox = footerParagraph.AddTextBox("Native footer text box", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
            footerTextBox.HorizontalAlignment = WordHorizontalPlacement.Right;

            document.AddParagraph("Native text box body");
            document.Save();
            conversionReport = (document.ConvertToPdfWithEvidence(options).Save(pdfPath)).Report;
        }

        Assert.DoesNotContain(conversionReport.Warnings, warning => warning.Code == "native-header-footer-text-box-unsupported");

        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        string text = pdf.GetPage(1).Text;
        Assert.Contains("Native header text box", text);
        Assert.Contains("Native footer text box", text);
        Assert.Contains("Native text box body", text);
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Maps_HeaderFooter_Vml_TextPath_Text() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeHeaderFooterVmlTextPath.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeHeaderFooterVmlTextPath.pdf");
        var options = new WordPdfExportOptions {
            IncludePageNumbers = false
        };

        using (WordDocument document = WordDocument.Create(docPath)) {
            _ = document.PageSetup.Header;
            WordHeader header = RequireSectionHeader(document, 0, HeaderFooterValues.Default);
            header.Edit(document, h => h.Append(CreateNativeHeaderFooterTextPathParagraph("Native WordArt header")));

            document.AddParagraph("Native textpath body");
            document.Save();
            document.SaveAsPdf(pdfPath, options);
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        string text = pdf.GetPage(1).Text;
        Assert.Contains("Native WordArt header", text);
        Assert.Contains("Native textpath body", text);
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Maps_HeaderFooter_Shapes() {
        OfficeIMO.Pdf.PdfConversionReport conversionReport;
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeHeaderFooterShapes.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeHeaderFooterShapes.pdf");
        var options = new WordPdfExportOptions {
            IncludePageNumbers = false
        };

        using (WordDocument document = WordDocument.Create(docPath)) {
            _ = document.PageSetup.Header;
            WordHeader header = RequireSectionHeader(document, 0, HeaderFooterValues.Default);
            header.AddShape(OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(36), OfficeIMO.OfficeLength.Points(16), new WordShapeOptions { FillColor = OfficeIMO.OfficeColor.Parse("#99ccff"), StrokeColor = OfficeIMO.OfficeColor.Parse("#003366"), StrokeWidth = OfficeIMO.OfficeLength.Points(1.5), Vml = true });

            WordFooter footer = RequireSectionFooter(document, 0, HeaderFooterValues.Default);
            WordParagraph footerParagraph = footer.AddParagraph();
            footerParagraph.Alignment = OfficeAlignment.Right;
            footerParagraph.AddShape(OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(34), OfficeIMO.OfficeLength.Points(14), new WordShapeOptions { FillColor = OfficeIMO.OfficeColor.Parse("#ffe699"), StrokeColor = OfficeIMO.OfficeColor.Parse("#663300"), StrokeWidth = OfficeIMO.OfficeLength.Points(1.25), Vml = true });

            document.AddParagraph("Native header footer shape body");
            document.Save();
            conversionReport = (document.ConvertToPdfWithEvidence(options).Save(pdfPath)).Report;
        }

        Assert.DoesNotContain(conversionReport.Warnings, warning => warning.Code == "native-header-footer-shape-unsupported");

        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        string text = pdf.GetPage(1).Text;
        Assert.Contains("Native header footer shape body", text);

        string content = PdfOperatorSearchText.From(File.ReadAllBytes(pdfPath));
        Assert.Contains("0.6 0.8 1 rg", content);
        Assert.Contains("1 0.902 0.6 rg", content);
        Assert.Contains("0 0.2 0.4 RG", content);
        Assert.Contains("0.4 0.2 0 RG", content);
        Assert.Contains(" re B", content);
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Maps_HeaderFooter_Images() {
        OfficeIMO.Pdf.PdfConversionReport conversionReport;
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeHeaderFooterImages.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeHeaderFooterImages.pdf");
        string imagePath = Path.Combine(_directoryWithImages, "EvotecLogo.png");
        var options = new WordPdfExportOptions {
            IncludePageNumbers = false
        };

        using (WordDocument document = WordDocument.Create(docPath)) {
            _ = document.PageSetup.Header;
            WordParagraph headerParagraph = RequireSectionHeader(document, 0, HeaderFooterValues.Default).AddParagraph("Native image header");
            headerParagraph.Alignment = OfficeAlignment.Center;
            headerParagraph.AddImage(imagePath, OfficeIMO.OfficeLength.Pixels(32), OfficeIMO.OfficeLength.Pixels(32));

            WordTable footerTable = RequireSectionFooter(document, 0, HeaderFooterValues.Default).AddTable(1, 3, WordTableStyle.TableNormal);
            footerTable.Rows[0].Cells[2].Paragraphs[0].AddImage(imagePath, OfficeIMO.OfficeLength.Pixels(32), OfficeIMO.OfficeLength.Pixels(32));

            document.AddParagraph("Native header/footer image body");
            document.Save();
            conversionReport = (document.ConvertToPdfWithEvidence(options).Save(pdfPath)).Report;
        }

        Assert.DoesNotContain(conversionReport.Warnings, warning => warning.Code == "NativeHeaderFooterImageUnsupported");

        byte[] bytes = File.ReadAllBytes(pdfPath);
        string rawPdf = PdfOperatorSearchText.From(bytes);
        int imageObjectCount = rawPdf.Split(new[] { "/Subtype /Image" }, StringSplitOptions.None).Length - 1;
        int imageDrawCount = ReadPdfPageContent(bytes).Split(new[] { "/Im" }, StringSplitOptions.None).Length - 1;
        Assert.True(imageObjectCount >= 1, "Expected native header and footer images to be emitted as image XObjects.");
        Assert.True(imageDrawCount >= 2, "Expected native header and footer image placements to draw image XObjects.");

        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        string text = pdf.GetPage(1).Text;
        Assert.Contains("Native image header", text);
        Assert.Contains("Native header/footer image body", text);
        Assert.DoesNotContain("Page 1", text, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Maps_HeaderFooter_PictureControls_To_Images() {
        OfficeIMO.Pdf.PdfConversionReport conversionReport;
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeHeaderFooterPictureControls.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeHeaderFooterPictureControls.pdf");
        string imagePath = Path.Combine(_directoryWithImages, "EvotecLogo.png");
        var options = new WordPdfExportOptions {
            IncludePageNumbers = false
        };

        using (WordDocument document = WordDocument.Create(docPath)) {
            _ = document.PageSetup.Header;
            WordParagraph headerParagraph = RequireSectionHeader(document, 0, HeaderFooterValues.Default).AddParagraph("Native picture-control header");
            headerParagraph.Alignment = OfficeAlignment.Center;
            headerParagraph.AddPictureControl(imagePath, OfficeLength.Pixels(32), OfficeLength.Pixels(32), "Header Logo", "HeaderLogo");

            WordTable footerTable = RequireSectionFooter(document, 0, HeaderFooterValues.Default).AddTable(1, 3, WordTableStyle.TableNormal);
            footerTable.Rows[0].Cells[2].Paragraphs[0].AddPictureControl(imagePath, OfficeLength.Pixels(32), OfficeLength.Pixels(32), "Footer Logo", "FooterLogo");

            document.AddParagraph("Native header/footer picture-control body");
            document.Save();
            conversionReport = (document.ConvertToPdfWithEvidence(options).Save(pdfPath)).Report;
        }

        Assert.DoesNotContain(conversionReport.Warnings, warning => warning.Code == "native-header-footer-content-control-unsupported");

        byte[] bytes = File.ReadAllBytes(pdfPath);
        string rawPdf = PdfOperatorSearchText.From(bytes);
        int imageObjectCount = rawPdf.Split(new[] { "/Subtype /Image" }, StringSplitOptions.None).Length - 1;
        int imageDrawCount = ReadPdfPageContent(bytes).Split(new[] { "/Im" }, StringSplitOptions.None).Length - 1;
        Assert.True(imageObjectCount >= 1, "Expected native header and footer picture controls to be emitted as image XObjects.");
        Assert.True(imageDrawCount >= 2, "Expected native header and footer picture-control placements to draw image XObjects.");

        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        string text = pdf.GetPage(1).Text;
        Assert.Contains("Native picture-control header", text);
        Assert.Contains("Native header/footer picture-control body", text);
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Bounds_Header_PictureControls_Per_Paragraph() {
        string imagePath = Path.Combine(_directoryWithImages, "EvotecLogo.png");
        using WordDocument document = WordDocument.Create();
        _ = document.PageSetup.Header;
        WordParagraph header = RequireSectionHeader(document, 0, HeaderFooterValues.Default).AddParagraph();
        header.AddPictureControl(imagePath, OfficeLength.Pixels(32), OfficeLength.Pixels(32), "First", "First");
        header.AddPictureControl(imagePath, OfficeLength.Pixels(32), OfficeLength.Pixels(32), "Second", "Second");
        document.AddParagraph("Body");

        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => document.ConvertToPdfWithEvidence(
            new WordPdfExportOptions { MaxImagesPerParagraph = 1 }));
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Maps_HeaderFooter_RepeatingSections_To_Text_Items() {
        OfficeIMO.Pdf.PdfConversionReport conversionReport;
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeHeaderFooterRepeatingSections.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeHeaderFooterRepeatingSections.pdf");
        var options = new WordPdfExportOptions {
            IncludePageNumbers = false
        };

        using (WordDocument document = WordDocument.Create(docPath)) {
            _ = document.PageSetup.Header;
            WordRepeatingSection headerRepeating = RequireSectionHeader(document, 0, HeaderFooterValues.Default)
                .AddParagraph("Native header repeating section: ")
                .AddRepeatingSection("HeaderTasks", "HeaderTasks", "HeaderTasksTag");
            headerRepeating.TextItems(new[] { "Header item one", "Header item two" });

            WordTable footerTable = RequireSectionFooter(document, 0, HeaderFooterValues.Default).AddTable(1, 3, WordTableStyle.TableNormal);
            WordRepeatingSection footerRepeating = footerTable.Rows[0].Cells[2].Paragraphs[0]
                .AddRepeatingSection("FooterTasks", "FooterTasks", "FooterTasksTag");
            footerRepeating.TextItems(new[] { "Footer item one", "Footer item two" });

            document.AddParagraph("Native header/footer repeating-section body");
            document.Save();
            conversionReport = (document.ConvertToPdfWithEvidence(options).Save(pdfPath)).Report;
        }

        Assert.DoesNotContain(conversionReport.Warnings, warning => warning.Code == "native-header-footer-content-control-unsupported");

        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        string text = pdf.GetPage(1).Text;
        Assert.Contains("Native header repeating section:", text);
        Assert.Contains("Header item one", text);
        Assert.Contains("Header item two", text);
        Assert.Contains("Footer item one", text);
        Assert.Contains("Footer item two", text);
        Assert.Contains("Native header/footer repeating-section body", text);
    }

    // Headers and footers are outside the content of a tagged file, where a field is not allowed. The values stand there as text.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_OfficeIMOEngine_Maps_HeaderFooter_FormControls_To_One_Field_On_Every_Page(bool tagged) {
        OfficeIMO.Pdf.PdfConversionReport conversionReport;
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeHeaderFooterFormControls.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeHeaderFooterFormControls.pdf");
        var options = new WordPdfExportOptions {
            IncludePageNumbers = false
        };
        if (tagged) options.PdfOptions.TaggedStructureMode = PdfCore.PdfTaggedStructureMode.CatalogMarkers;

        using (WordDocument document = WordDocument.Create(docPath)) {
            _ = document.PageSetup.Header;
            WordHeader header = RequireSectionHeader(document, 0, HeaderFooterValues.Default);
            header.AddParagraph("Native header approval: ").AddCheckBox(true, "Header Approval", "HeaderApproval");
            header.AddParagraph("Native header due: ").AddDatePicker(new DateTime(2026, 5, 31), "Header Due", "HeaderDue");

            WordTable footerTable = RequireSectionFooter(document, 0, HeaderFooterValues.Default).AddTable(1, 3, WordTableStyle.TableNormal);
            footerTable.Rows[0].Cells[0].Paragraphs[0].Text = "Native footer region: ";
            footerTable.Rows[0].Cells[0].Paragraphs[0].AddDropDownList(new[] { "North", "South" }, "Footer Region", "FooterRegion");
            footerTable.Rows[0].Cells[2].Paragraphs[0].Text = "Native footer status: ";
            footerTable.Rows[0].Cells[2].Paragraphs[0].AddComboBox(new[] { "Red", "Blue" }, "Footer Status", "FooterStatus", defaultValue: "Blue");

            document.AddParagraph("Native header/footer form-control body").AddBreak(WordBreakType.Page);
            document.AddParagraph("Second page");
            document.Save();
            conversionReport = (document.ConvertToPdfWithEvidence(options).Save(pdfPath)).Report;
        }

        Assert.DoesNotContain(conversionReport.Warnings, warning => warning.Code == "native-header-footer-content-control-unsupported");

        byte[] bytes = File.ReadAllBytes(pdfPath);
        PdfCore.PdfDocumentInfo info = PdfCore.PdfInspector.Inspect(bytes);
        if (tagged) Assert.Empty(info.FormFields);
        else Assert.Equal(new[] { "FooterRegion=North", "FooterStatus=Blue", "HeaderApproval=Yes", "HeaderDue=2026-05-31" },
            info.FormFields.Select(field => field.Name + "=" + field.Value).OrderBy(field => field, StringComparer.Ordinal));
        Assert.All(info.FormFields, field => Assert.Equal(new int?[] { 1, 2 }, field.Widgets.Select(widget => widget.PageNumber)));

        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        string text = pdf.GetPage(2).Text;
        Assert.Contains("Native header approval:", text);
        Assert.DoesNotContain("[x]", text);
        if (tagged) Assert.Contains("2026-05-31", text);
        Assert.Contains("Native footer status:" + (tagged ? " Blue" : null), text);
        Assert.Contains("Second page", text);
    }

    private static Paragraph CreateNativeHeaderFooterTextPathParagraph(string text) {
        var textPath = new DocumentFormat.OpenXml.Vml.TextPath {
            On = true,
            FitShape = true,
            Style = "font-family:\"Calibri\";font-size:1pt",
            String = text
        };

        var shape = new DocumentFormat.OpenXml.Vml.Shape(textPath) {
            Id = "NativeHeaderFooterTextPath",
            Type = "#_x0000_t136",
            Style = "position:absolute;margin-left:0;margin-top:0;width:320pt;height:72pt;rotation:315;mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;mso-position-vertical-relative:margin",
            FillColor = "silver",
            Stroked = false
        };
        shape.SetAttribute(new OpenXmlAttribute("allowincell", "urn:schemas-microsoft-com:office:office", "false"));

        return new Paragraph(new Run(new Picture(shape)));
    }
}
