using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using OfficeIMO.Pdf;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void Test_WordDocument_SaveAsPdf() {
        var docPath = Path.Combine(_directoryWithFiles, "PdfSample.docx");
        var pdfPath = Path.Combine(_directoryWithFiles, "PdfSample.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            _ = document.PageSetup.Header;
            var defaultHeader = RequireSectionHeader(document, 0, HeaderFooterValues.Default);
            var defaultFooter = RequireSectionFooter(document, 0, HeaderFooterValues.Default);
            defaultHeader.AddParagraph("Sample Header");
            WordTable headerTable = defaultHeader.AddTable(1, 1);
            headerTable.Rows[0].Cells[0].Paragraphs[0].Text = "H1";
            defaultFooter.AddParagraph("Sample Footer");
            WordTable footerTable = defaultFooter.AddTable(1, 1);
            footerTable.Rows[0].Cells[0].Paragraphs[0].Text = "F1";

            WordParagraph heading = document.AddParagraph("Heading One");
            heading.Style = WordParagraphStyle.Heading1;

            WordParagraph formatted = document.AddParagraph("Centered Bold Italic Underlined");
            formatted.Bold = true;
            formatted.Italic = true;
            formatted.UnderlineStyle = OfficeTextDecorationStyle.Single;
            formatted.Alignment = OfficeAlignment.Center;

            WordList list = document.AddList(WordListStyle.ArticleSections);
            list.AddItem("Numbered Item 1");
            list.AddItem("Numbered Item 2");

            WordTable table = document.AddTable(2, 2);
            table.Rows[0].Cells[0].Paragraphs[0].Text = "A1";
            table.Rows[0].Cells[1].Paragraphs[0].Text = "B1";
            table.Rows[1].Cells[0].Paragraphs[0].Text = "A2";
            table.Rows[1].Cells[1].Paragraphs[0].Text = "B2";
            WordTable nested = table.Rows[0].Cells[0].AddTable(1, 1);
            nested.Rows[0].Cells[0].Paragraphs[0].Text = "N1";

            string imagePath = Path.Combine(_directoryWithImages, "EvotecLogo.png");
            document.AddParagraph().AddImage(imagePath, OfficeIMO.OfficeLength.Pixels(50), OfficeIMO.OfficeLength.Pixels(50));

            document.Save();
            document.SaveAsPdf(pdfPath);
        }

        Assert.True(File.Exists(pdfPath));
    }

    [Fact]
    public void Test_WordDocument_SaveAsPdf_HeaderFooterImagesScaling() {
        var docPath = Path.Combine(_directoryWithFiles, "PdfHeaderFooterImages.docx");
        var pdfPath = Path.Combine(_directoryWithFiles, "PdfHeaderFooterImages.pdf");
        string imagePath = Path.Combine(_directoryWithImages, "EvotecLogo.png");

        using (WordDocument document = WordDocument.Create(docPath)) {
            _ = document.PageSetup.Header;
            var header = RequireSectionHeader(document, 0, HeaderFooterValues.Default);
            var footer = RequireSectionFooter(document, 0, HeaderFooterValues.Default);
            header.AddParagraph().AddImage(imagePath, OfficeIMO.OfficeLength.Pixels(20), OfficeIMO.OfficeLength.Pixels(20));
            footer.AddParagraph().AddImage(imagePath, OfficeIMO.OfficeLength.Pixels(400), OfficeIMO.OfficeLength.Pixels(400));
            document.Save();
            document.SaveAsPdf(pdfPath);
        }

        Assert.True(File.Exists(pdfPath));
    }

    [Fact]
    public void Test_WordDocument_SaveAsPdf_ToMemoryStream() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfStreamSample.docx");

        using (WordDocument document = WordDocument.Create(docPath)) {
            document.AddParagraph("Hello World");

            using (MemoryStream pdfStream = new MemoryStream()) {
                document.SaveAsPdf(pdfStream);
                Assert.True(pdfStream.Length > 0);
            }
        }
    }

    [Fact]
    public void Test_WordDocument_SaveAsPdf_ToByteArray() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfByteArraySample.docx");

        using (WordDocument document = WordDocument.Create(docPath)) {
            document.AddParagraph("Hello World");
            document.Save();

            byte[] bytes = document.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
            Assert.NotNull(bytes);
            Assert.True(bytes.Length > 100);
            string header = Encoding.ASCII.GetString(bytes, 0, 4);
            Assert.Equal("%PDF", header);
            string trailer = Encoding.ASCII.GetString(bytes, bytes.Length - 5, 5);
            Assert.Contains("EOF", trailer);
        }
    }

    [Fact]
    public void Test_WordDocument_SaveAsPdf_ToFileStream() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfFileStreamSample.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfFileStreamSample.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            document.AddParagraph("Hello World");
            document.Save();

            using (FileStream fileStream = File.Create(pdfPath)) {
                document.SaveAsPdf(fileStream);
            }
        }

        Assert.True(File.Exists(pdfPath));
    }

    [Fact]
    public void Test_WordDocument_SaveAsPdf_CreatesDirectory() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfCreateDir.docx");
        string pdfDir = Path.Combine(_directoryWithFiles, "MissingDir");
        string pdfPath = Path.Combine(pdfDir, "PdfCreateDir.pdf");

        if (Directory.Exists(pdfDir)) {
            Directory.Delete(pdfDir, true);
        }

        using (WordDocument document = WordDocument.Create(docPath)) {
            document.AddParagraph("Hello World");
            document.Save();
            document.SaveAsPdf(pdfPath);
        }

        Assert.True(File.Exists(pdfPath));
    }

    [Fact]
    public void Test_WordDocument_SaveAsPdf_NullPath_Throws() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNullPath.docx");

        using (WordDocument document = WordDocument.Create(docPath)) {
            document.AddParagraph("Hello World");
            document.Save();
            Assert.Throws<ArgumentNullException>(() => document.SaveAsPdf((string)null!));
        }
    }

    [Theory]
    [InlineData("")]
    [InlineData(" ")]
    public void Test_WordDocument_SaveAsPdf_EmptyOrWhitespacePath_Throws(string path) {
        string docPath = Path.Combine(_directoryWithFiles, "PdfEmptyPath.docx");

        using (WordDocument document = WordDocument.Create(docPath)) {
            document.AddParagraph("Hello World");
            document.Save();
            var ex = Assert.Throws<ArgumentException>(() => document.SaveAsPdf(path));
            Assert.Equal("path", ex.ParamName);
        }
    }

    [Fact]
    public void Test_WordDocument_SaveAsPdf_DirectoryPath_Throws() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfDirectoryPath.docx");

        using (WordDocument document = WordDocument.Create(docPath)) {
            document.AddParagraph("Hello World");
            document.Save();

            var ex = Assert.Throws<ArgumentException>(() => document.SaveAsPdf(_directoryWithFiles));
            Assert.Contains("directory", ex.Message, StringComparison.OrdinalIgnoreCase);
        }
    }

    [Fact]
    public void Test_WordDocument_SaveAsPdf_NullDocument_Throws() {
        Assert.Throws<ArgumentNullException>(() => WordPdfConverterExtensions.SaveAsPdf(null!, "file.pdf"));
    }

    [Fact]
    public void Test_WordDocument_SaveAsPdf_CustomParagraphFont() {
        string font = "Courier New";
        string docPath = Path.Combine(_directoryWithFiles, "PdfCustomParagraphFont.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfCustomParagraphFont.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            WordParagraph p = document.AddParagraph("Hello World");
            p.FontFamily = font;
            document.Save();
            document.SaveAsPdf(pdfPath);
        }

        Assert.True(File.Exists(pdfPath));
        AssertPdfUsesAnyFont(pdfPath, MonospacePdfFontNameParts);
    }

    [Fact]
    public void Test_WordDocument_SaveAsPdf_CustomDefaultFont() {
        string font = "Times New Roman";
        string docPath = Path.Combine(_directoryWithFiles, "PdfCustomDefaultFont.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfCustomDefaultFont.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            document.AddParagraph("Hello World");
            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions { PdfOptions = { FontFamily = font } });
        }

        Assert.True(File.Exists(pdfPath));
        AssertPdfUsesFont(pdfPath, "Times");
    }

    [Fact]
    public void Test_WordDocument_SaveAsPdf_ExplicitMappedDefaultFontFamily_StaysOnStandardFamily() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfExplicitSerifDefaultFont.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfExplicitSerifDefaultFont.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            document.AddParagraph("Hello explicit serif default font");
            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions { PdfOptions = { FontFamily = "serif" } });
        }

        Assert.True(File.Exists(pdfPath));
        AssertPdfUsesFont(pdfPath, "Times");
    }

    [Fact]
    public void Test_WordDocument_SaveAsPdf_DocumentDefaultFont() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfDocumentDefaultFont.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfDocumentDefaultFont.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            document.Settings.FontFamily = "Consolas";
            document.AddParagraph("Hello document default font");
            document.Save();
            document.SaveAsPdf(pdfPath);
        }

        Assert.True(File.Exists(pdfPath));
        AssertPdfUsesAnyFont(pdfPath, MonospacePdfFontNameParts);
    }

    [Fact]
    public void Test_WordDocument_SaveAsPdf_DocumentMappedDefaultFont_StaysOnStandardFamily() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfDocumentMappedDefaultFont.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfDocumentMappedDefaultFont.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            document.Settings.FontFamily = "serif";
            document.AddParagraph("Hello mapped document default font");
            document.Save();
            document.SaveAsPdf(pdfPath);
        }

        Assert.True(File.Exists(pdfPath));
        AssertPdfUsesFont(pdfPath, "Times");
    }

    [Fact]
    public void Test_WordDocument_SaveAsPdf_MissingDefaultFont_Leaves_HighAnsi_Font_To_Characters_Beyond_Ascii() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfDocumentDefaultFontHighAnsiFallback.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfDocumentDefaultFontHighAnsiFallback.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            document.Settings.FontFamily = "OfficeIMO Missing Theme Font";
            document.Settings.FontFamilyHighAnsi = "Times New Roman";
            document.AddParagraph("Hello HighAnsi fallback font \u00e9");
            document.Save();
            document.SaveAsPdf(pdfPath);
        }

        Assert.True(File.Exists(pdfPath));
        AssertMissingAsciiFontLeavesAccentToTimes(pdfPath, "Hello HighAnsi fallback font \u00e9");
    }

    [Fact]
    public void Test_WordDocument_SaveAsPdf_RequestedUnavailableFont_FallsBack_To_DocumentDefaultFont() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfUnavailableRequestedFontFallsBack.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfUnavailableRequestedFontFallsBack.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            document.Settings.FontFamily = "OfficeIMO Missing Theme Font";
            document.Settings.FontFamilyHighAnsi = "Times New Roman";
            document.AddParagraph("Hello unavailable requested font fallback \u00e9");
            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions { PdfOptions = { FontFamily = "OfficeIMO Missing Requested Font" } });
        }

        Assert.True(File.Exists(pdfPath));
        AssertMissingAsciiFontLeavesAccentToTimes(pdfPath, "Hello unavailable requested font fallback \u00e9");
    }

    [Fact]
    public void Test_WordDocument_SaveAsPdf_Preserves_Default_And_Distinct_Run_Fonts_During_Font_Prepass() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfDefaultFontSlotPrepass.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfDefaultFontSlotPrepass.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            document.AddParagraph("Styled serif").FontFamily("Georgia");
            document.AddParagraph("Default serif");
            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                PdfOptions = { FontFamily = "Times New Roman", ResourcePolicy = PdfCore.PdfResourcePolicy.CreateTrustedHost() }
            });
        }

        Assert.True(File.Exists(pdfPath));
        AssertPdfUsesFont(pdfPath, "Times");
        if (PdfCore.PdfEmbeddedFontFamily.TryFromSystem("Georgia", out _)) {
            AssertPdfUsesFont(pdfPath, "Georgia");
        } else {
            AssertPdfDoesNotUseFont(pdfPath, "Georgia");
        }
    }

    [Theory]
    [InlineData(OfficePageOrientation.Portrait)]
    [InlineData(OfficePageOrientation.Landscape)]
    public void Test_WordDocument_SaveAsPdf_PageOrientation(OfficePageOrientation orientation) {
        string docPath = Path.Combine(_directoryWithFiles, $"PdfOrientation{orientation}.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, $"PdfOrientation{orientation}.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            document.AddParagraph("Hello World");
            document.Save();

            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                Orientation = orientation,
                PageSize = global::OfficeIMO.OfficePageSizes.A4
            });
        }

        Assert.True(File.Exists(pdfPath));

        string pdfContent = PdfOperatorSearchText.From(File.ReadAllBytes(pdfPath));
        Match mediaBox = Regex.Match(pdfContent, @"/MediaBox\s*\[\s*0\s+0\s+(?<w>[0-9\.]+)\s+(?<h>[0-9\.]+)\s*\]");
        Assert.True(mediaBox.Success, "MediaBox not found");
        double width = double.Parse(mediaBox.Groups["w"].Value, CultureInfo.InvariantCulture);
        double height = double.Parse(mediaBox.Groups["h"].Value, CultureInfo.InvariantCulture);
        if (orientation == OfficePageOrientation.Landscape) {
            Assert.True(width > height);
        } else {
            Assert.True(height > width);
        }
    }

    [Theory]
    [InlineData("Portrait")]
    [InlineData("Landscape")]
    public void Test_WordDocument_SaveAsPdf_SectionOrientationWithoutPageSize(string orientationValue) {
        OfficePageOrientation orientation = orientationValue == "Landscape" ? OfficePageOrientation.Landscape : OfficePageOrientation.Portrait;
        string docPath = Path.Combine(_directoryWithFiles, $"PdfSectionOrientation{orientationValue}.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, $"PdfSectionOrientation{orientationValue}.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            document.Sections[0].PageSetup.Size.Orientation = orientation;
            document.AddParagraph("Hello World");
            document.SaveAsPdf(pdfPath);
        }

        Assert.True(File.Exists(pdfPath));

        string pdfContent = PdfOperatorSearchText.From(File.ReadAllBytes(pdfPath));
        Match mediaBox = Regex.Match(pdfContent, @"/MediaBox\s*\[\s*0\s+0\s+(?<w>[0-9\.]+)\s+(?<h>[0-9\.]+)\s*\]");
        Assert.True(mediaBox.Success, "MediaBox not found");
        double width = double.Parse(mediaBox.Groups["w"].Value, CultureInfo.InvariantCulture);
        double height = double.Parse(mediaBox.Groups["h"].Value, CultureInfo.InvariantCulture);
        if (orientation == OfficePageOrientation.Landscape) {
            Assert.True(width > height);
        } else {
            Assert.True(height > width);
        }
    }

    [Fact]
    public void Test_WordDocument_SaveAsPdf_CustomPageSize() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfCustomSize.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfCustomSize.pdf");
        global::OfficeIMO.OfficePageSize size = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(300),OfficeIMO.OfficeLength.Points(500));

        using (WordDocument document = WordDocument.Create(docPath)) {
            document.AddParagraph("Hello World");

            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                PageSize = size
            });
        }

        Assert.True(File.Exists(pdfPath));

        string pdfContent = PdfOperatorSearchText.From(File.ReadAllBytes(pdfPath));
        Match mediaBox = Regex.Match(pdfContent, @"/MediaBox\s*\[\s*0\s+0\s+(?<w>[0-9\.]+)\s+(?<h>[0-9\.]+)\s*\]");
        Assert.True(mediaBox.Success, "MediaBox not found");
        double width = double.Parse(mediaBox.Groups["w"].Value, CultureInfo.InvariantCulture);
        double height = double.Parse(mediaBox.Groups["h"].Value, CultureInfo.InvariantCulture);
        Assert.True(System.Math.Abs(width - size.Width.ToPoints()) < 1);
        Assert.True(System.Math.Abs(height - size.Height.ToPoints()) < 1);
    }

    [Fact]
    public void Test_WordDocument_SaveAsPdf_CustomMargins() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfCustomMargins.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfCustomMargins.pdf");
        const double marginCm = 2;

        using (WordDocument document = WordDocument.Create(docPath)) {
            document.AddParagraph("Hello World");

            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Centimeters(marginCm))
            });
        }

        Assert.True(File.Exists(pdfPath));

        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        var hello = Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "Hello");
        double expectedMarginPoints = marginCm * 72D / 2.54D;
        Assert.InRange(hello.BoundingBox.Left, expectedMarginPoints - 2D, expectedMarginPoints + 4D);
    }

    [Fact]
    public void Test_WordDocument_SaveAsPdf_MixedMargins() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfMixedMargins.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfMixedMargins.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            document.AddParagraph("Hello World");
            document.Save();

            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                Margins = new global::OfficeIMO.OfficeInsets(OfficeIMO.OfficeLength.Centimeters(1),OfficeIMO.OfficeLength.Centimeters(3),OfficeIMO.OfficeLength.Centimeters(2),OfficeIMO.OfficeLength.Centimeters(2))
            });
        }

        Assert.True(File.Exists(pdfPath));

        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        var hello = Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "Hello");
        double expectedLeftMarginPoints = 72D / 2.54D;
        Assert.InRange(hello.BoundingBox.Left, expectedLeftMarginPoints - 2D, expectedLeftMarginPoints + 4D);
    }

    [Fact]
    public void Test_WordDocument_SaveAsPdf_Hyperlink() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfHyperlink.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfHyperlink.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            document.AddHyperlink("OfficeIMO", new Uri("https://evotec.xyz"), new WordHyperlinkOptions { ApplyStyle = true });
            document.Save();

            document.SaveAsPdf(pdfPath);
        }

        Assert.True(File.Exists(pdfPath));

        string pdfContent = PdfOperatorSearchText.From(File.ReadAllBytes(pdfPath));
        Assert.Contains("/URI (https://evotec.xyz", pdfContent);
    }

    [Fact]
    public void Test_WordDocument_SaveAsPdf_SectionPageSettings() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfSectionPageSettings.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfSectionPageSettings.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            document.Sections[0].PageSetup.Size.PaperSize = WordPaperSize.A4;
            document.Sections[0].PageSetup.Size.Orientation = OfficePageOrientation.Landscape;
            document.AddParagraph("Section1");

            WordSection section2 = document.AddSection();
            section2.PageSetup.Size.PaperSize = WordPaperSize.A5;
            section2.PageSetup.Size.Orientation = OfficePageOrientation.Portrait;
            section2.AddParagraph("Section2");

            document.Save();
            document.SaveAsPdf(pdfPath);
        }

        Assert.True(File.Exists(pdfPath));

        string pdfContent = PdfOperatorSearchText.From(File.ReadAllBytes(pdfPath));
        MatchCollection boxes = Regex.Matches(pdfContent, @"/MediaBox\s*\[\s*0\s+0\s+(?<w>[0-9\.]+)\s+(?<h>[0-9\.]+)\s*\]");
        Assert.Equal(2, boxes.Count);

        double w1 = double.Parse(boxes[0].Groups["w"].Value, CultureInfo.InvariantCulture);
        double h1 = double.Parse(boxes[0].Groups["h"].Value, CultureInfo.InvariantCulture);
        global::OfficeIMO.OfficePageSize a4 = global::OfficeIMO.OfficePageSizes.A4.Landscape();
        Assert.True(System.Math.Abs(w1 - a4.Width.ToPoints()) < 1);
        Assert.True(System.Math.Abs(h1 - a4.Height.ToPoints()) < 1);

        double w2 = double.Parse(boxes[1].Groups["w"].Value, CultureInfo.InvariantCulture);
        double h2 = double.Parse(boxes[1].Groups["h"].Value, CultureInfo.InvariantCulture);
        Assert.True(System.Math.Abs(w2 - global::OfficeIMO.OfficePageSizes.A5.Width.ToPoints()) < 1);
        Assert.True(System.Math.Abs(h2 - global::OfficeIMO.OfficePageSizes.A5.Height.ToPoints()) < 1);

        Assert.True(w1 > h1);
        Assert.True(h2 > w2);
    }

    [Fact]
    public void Test_WordDocument_SaveAsPdf_BookmarkLink() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfBookmarkLink.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfBookmarkLink.pdf");

        using (WordDocument document = WordDocument.Create(docPath)) {
            var target = document.AddParagraph("Bookmark target");
            target.AddBookmark("TargetBookmark");
            document.AddBookmarkLink("Go to bookmark", "TargetBookmark");
            document.Save();

            document.SaveAsPdf(pdfPath);
        }

        Assert.True(File.Exists(pdfPath));

        PdfCore.PdfDocumentReadResult logical = PdfCore.PdfDocumentReadResult.Load(File.ReadAllBytes(pdfPath), new PdfCore.PdfTextLayoutOptions {
            ForceSingleColumn = true
        });
        PdfDocumentInfo logicalInfo = PdfDocument.Load(File.ReadAllBytes(pdfPath)).Inspect();
        Assert.Contains(logicalInfo.NamedDestinations, destination => destination.Name == "TargetBookmark");
        Assert.Contains(logical.GetLinksByDestinationName("TargetBookmark"), link => link.IsNamedDestinationLink);
    }

    private static int IndexOf(byte[] buffer, byte[] pattern, int start) {
        for (int i = start; i <= buffer.Length - pattern.Length; i++) {
            int j = 0;
            for (; j < pattern.Length; j++) {
                if (buffer[i + j] != pattern[j]) {
                    break;
                }
            }
            if (j == pattern.Length) {
                return i;
            }
        }
        return -1;
    }

    private static string ReadFirstPdfStreamContent(byte[] bytes) {
        int start = FindPdfStreamDataStart(bytes);
        Assert.True(start >= 0, "stream marker not found");

        byte[] endPattern = Encoding.ASCII.GetBytes("endstream");
        int end = IndexOf(bytes, endPattern, start);
        Assert.True(end >= 0, "endstream marker not found");

        int length = end - start;
        while (length > 0 && (bytes[start + length - 1] == '\r' || bytes[start + length - 1] == '\n')) {
            length--;
        }

        byte[] streamData = new byte[length];
        Array.Copy(bytes, start, streamData, 0, length);

        if (TryInflatePdfStream(streamData, 0, streamData.Length, out string inflated)) {
            return inflated;
        }

        if (streamData.Length > 6 &&
            TryInflatePdfStream(streamData, 2, streamData.Length - 6, out inflated)) {
            return inflated;
        }

        return Encoding.GetEncoding("ISO-8859-1").GetString(streamData);
    }

    private static string ReadPdfPageContent(byte[] bytes, int pageNumber = 1) {
        var document = PdfCore.PdfReadDocument.Open(bytes);
        var (objects, _) = PdfCore.PdfSyntax.ParseObjects(bytes);
        int pageObjectNumber = document.Pages[pageNumber - 1].ObjectNumber;
        if (!objects.TryGetValue(pageObjectNumber, out PdfCore.PdfIndirectObject? pageObject) ||
            pageObject?.Value is not PdfCore.PdfDictionary pageDictionary) {
            throw new InvalidOperationException("Page object was not found.");
        }

        if (!pageDictionary.Items.TryGetValue("Contents", out PdfCore.PdfObject? contents) || contents is null) {
            throw new InvalidOperationException("Page contents were not found.");
        }

        var streams = new List<string>();
        AppendPdfPageContentStreams(objects, contents, streams);
        return string.Join("\n", streams);
    }

    private static void AppendPdfPageContentStreams(
        Dictionary<int, PdfCore.PdfIndirectObject> objects,
        PdfCore.PdfObject contents,
        List<string> streams) {
        if (contents is PdfCore.PdfReference reference) {
            if (objects.TryGetValue(reference.ObjectNumber, out PdfCore.PdfIndirectObject? indirect) &&
                indirect?.Value is PdfCore.PdfStream stream) {
                streams.Add(PdfOperatorSearchText.Decode(stream, objects));
            }

            return;
        }

        if (contents is PdfCore.PdfArray array) {
            foreach (PdfCore.PdfObject item in array.Items) {
                AppendPdfPageContentStreams(objects, item, streams);
            }
        }
    }

    private static int FindPdfStreamDataStart(byte[] bytes) {
        byte[] lfPattern = Encoding.ASCII.GetBytes("stream\n");
        int lfStart = IndexOf(bytes, lfPattern, 0);
        if (lfStart >= 0) {
            return lfStart + lfPattern.Length;
        }

        byte[] crlfPattern = Encoding.ASCII.GetBytes("stream\r\n");
        int crlfStart = IndexOf(bytes, crlfPattern, 0);
        return crlfStart >= 0 ? crlfStart + crlfPattern.Length : -1;
    }

    private static bool TryInflatePdfStream(byte[] bytes, int offset, int count, out string content) {
        try {
            using var source = new MemoryStream(bytes, offset, count);
            using var deflate = new System.IO.Compression.DeflateStream(source, System.IO.Compression.CompressionMode.Decompress);
            using var reader = new StreamReader(deflate, Encoding.GetEncoding("ISO-8859-1"));
            content = reader.ReadToEnd();
            return !string.IsNullOrEmpty(content);
        } catch (InvalidDataException) {
            content = string.Empty;
            return false;
        }
    }

    // The accented letter has the installed high-ANSI font, and the others the one that stands in for the missing ASCII font.
    private static void AssertMissingAsciiFontLeavesAccentToTimes(string pdfPath, string text) {
        AssertPdfUsesFont(pdfPath, "Times");
        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        var letters = pdf.GetPage(1).Letters.Where(letter => !string.IsNullOrWhiteSpace(letter.Value)).ToArray();
        Assert.StartsWith(text.Replace(" ", ""), string.Concat(letters.Select(letter => letter.Value)), StringComparison.Ordinal);
        bool cambria = PdfCore.PdfEmbeddedFontFamily.TryFromSystem("Cambria", out _);
        foreach (var letter in letters.Take(text.Count(character => character != ' '))) {
            bool times = letter.FontName!.Contains("Times", StringComparison.OrdinalIgnoreCase) || letter.FontName.Contains("LiberationSerif", StringComparison.OrdinalIgnoreCase);
            if (letter.Value == "\u00e9") Assert.True(times, letter.FontName);
            else if (cambria) Assert.Contains("Cambria", letter.FontName, StringComparison.Ordinal);
        }
    }

    private static void AssertPdfUsesFont(string pdfPath, string expectedFontNamePart) {
        string[] names = expectedFontNamePart == "Times"
            ? new[] { "Times", "LiberationSerif" } : new[] { expectedFontNamePart };
        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        Assert.Contains(pdf.GetPage(1).Letters, letter =>
            letter.FontName != null && names.Any(name => letter.FontName.Contains(name, StringComparison.OrdinalIgnoreCase)));
        string pdfContent = PdfOperatorSearchText.From(File.ReadAllBytes(pdfPath));
        Assert.True(names.Any(name => Regex.IsMatch(pdfContent, @"/BaseFont /(?:[A-Z]{6}\+)?" + Regex.Escape(name),
            RegexOptions.IgnoreCase)), "Expected the requested serif or its installed compatible substitute.");
    }

    private static void AssertPdfUsesAnyFont(string pdfPath, params string[] expectedFontNameParts) {
        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        Assert.Contains(pdf.GetPage(1).Letters, letter =>
            letter.FontName != null &&
            expectedFontNameParts.Any(expected => letter.FontName.Contains(expected, StringComparison.OrdinalIgnoreCase)));

        string pdfContent = PdfOperatorSearchText.From(File.ReadAllBytes(pdfPath));
        Assert.Contains(expectedFontNameParts, expected =>
            Regex.IsMatch(pdfContent, @"/BaseFont /(?:[A-Z]{6}\+)?" + Regex.Escape(expected), RegexOptions.IgnoreCase));
    }

    private static void AssertPdfDoesNotUseFont(string pdfPath, string fontNamePart) {
        string pdfContent = PdfOperatorSearchText.From(File.ReadAllBytes(pdfPath));
        Assert.DoesNotContain("/BaseFont /" + fontNamePart, pdfContent, StringComparison.OrdinalIgnoreCase);
    }
}
