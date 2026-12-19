using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Drawing;
using OfficeIMO.Word;
using A = DocumentFormat.OpenXml.Drawing;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using OfficeIMO.Word.Pdf;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void Test_WordDocument_SaveAsPdf_ImagesAndHyperlinks() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfImagesLinks.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfImagesLinks.pdf");
        string imagePath = Path.Combine(_directoryWithImages, "EvotecLogo.png");

        using (WordDocument document = WordDocument.Create(docPath)) {
            document.AddParagraph().AddImage(imagePath, OfficeIMO.OfficeLength.Pixels(50), OfficeIMO.OfficeLength.Pixels(50));
            document.AddHyperlink("OfficeIMO", new Uri("https://evotec.xyz"), new WordHyperlinkOptions { ApplyStyle = true });
            document.Save();
            document.SaveAsPdf(pdfPath);
        }

        Assert.True(File.Exists(pdfPath));
        string pdfContent = PdfOperatorSearchText.From(File.ReadAllBytes(pdfPath));
        Assert.Contains("/Subtype /Image", pdfContent);
        Assert.Contains("/URI (https://evotec.xyz", pdfContent);
    }

    [Theory]
    [InlineData(WordTextWrapping.InLineWithText, false)]
    [InlineData(WordTextWrapping.InLineWithText, true)]
    [InlineData(WordTextWrapping.Square, false)]
    [InlineData(WordTextWrapping.Square, true)]
    public void WordToPdf_RetainsImageOnlyCellHyperlink(WordTextWrapping wrapping, bool drawingClick) {
        const string target = "https://example.test/status-picture";
        const string altText = "Red status picture";
        using var source = new MemoryStream();
        using (WordDocument document = WordDocument.Create()) {
            WordTable table = document.AddTable(2, 1);
            table.Rows[0].Cells[0].Paragraphs[0].Text = "Status";
            using var image = new MemoryStream(OfficePngWriter.Encode(new OfficeRasterImage(16, 12, OfficeColor.Red)));
            WordImage picture = table.Rows[1].Cells[0].Paragraphs[0].AddImage(
                image, OfficeLength.Points(32), OfficeLength.Points(24), new WordImageOptions {
                    FileName = "status.png",
                    Wrapping = wrapping,
                    AltText = altText,
                    Hyperlink = drawingClick ? null : new Uri(target)
                });
            if (drawingClick) {
                string relationshipId = WordPartXml.MainPart(document).AddHyperlinkRelationship(target, true);
                WordNodeXml.Edit<DocumentFormat.OpenXml.Wordprocessing.Drawing>(document, picture.ImageDrawingNode, drawing => drawing.Descendants<DW.DocProperties>().Single()
                    .Append(new A.HyperlinkOnClick { Id = relationshipId }));
            }
            document.Save(source);
        }

        source.Position = 0;
        using WordDocument loaded = WordDocument.Load(source);
        using var destination = new MemoryStream();
        loaded.SaveAsPdf(destination, new WordPdfExportOptions { IncludePageNumbers = false });
        byte[] bytes = destination.ToArray();

        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        var page = pdf.GetPage(1);
        var imageBounds = Assert.Single(page.GetImages()).BoundingBox;
        using var readback = new MemoryStream(bytes, writable: false);
        var link = Assert.Single(OfficeIMO.Pdf.PdfDocument.Load(readback).Read().GetLinksByUri(target));
        Assert.Equal(altText, link.Contents);
        Assert.DoesNotContain(altText, page.Text, StringComparison.Ordinal);
        Assert.InRange(Math.Abs(link.X1 - imageBounds.Left), 0D, 0.05D);
        Assert.InRange(Math.Abs(link.X2 - imageBounds.Right), 0D, 0.05D);
        Assert.InRange(Math.Abs(link.Y1 - imageBounds.Bottom), 0D, 0.05D);
        Assert.InRange(Math.Abs(link.Y2 - imageBounds.Top), 0D, 0.05D);
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Renders_Paragraph_Aligned_Images() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeAlignedImages.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeAlignedImages.pdf");
        string imagePath = Path.Combine(_directoryWithImages, "EvotecLogo.png");

        using (WordDocument document = WordDocument.Create(docPath)) {
            WordParagraph left = document.AddParagraph();
            left.Alignment = OfficeAlignment.Left;
            left.AddImage(imagePath, OfficeIMO.OfficeLength.Pixels(48), OfficeIMO.OfficeLength.Pixels(48));

            WordParagraph center = document.AddParagraph();
            center.Alignment = OfficeAlignment.Center;
            center.AddImage(imagePath, OfficeIMO.OfficeLength.Pixels(48), OfficeIMO.OfficeLength.Pixels(48));

            WordParagraph right = document.AddParagraph();
            right.Alignment = OfficeAlignment.Right;
            right.AddImage(imagePath, OfficeIMO.OfficeLength.Pixels(48), OfficeIMO.OfficeLength.Pixels(48));

            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(300),OfficeIMO.OfficeLength.Points(260)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(30))
            });
        }

        string pdfContent = PdfOperatorSearchText.From(File.ReadAllBytes(pdfPath));
        Match mediaBox = Regex.Match(pdfContent, @"/MediaBox\s*\[0 0 (?<width>\d+(?:\.\d+)?) (?<height>\d+(?:\.\d+)?)\]");
        Assert.True(mediaBox.Success, "Expected generated PDF to expose a simple MediaBox.");

        double pageWidth = double.Parse(mediaBox.Groups["width"].Value, CultureInfo.InvariantCulture);
        const double margin = 30D;
        const double imageWidth = 36D;
        double[] imageXPositions = Regex.Matches(pdfContent, @"36 0 0 36 (?<x>-?\d+(?:\.\d+)?) -?\d+(?:\.\d+)? cm\s*/Im\d+ Do")
            .Cast<Match>()
            .Select(match => double.Parse(match.Groups["x"].Value, CultureInfo.InvariantCulture))
            .ToArray();

        Assert.True(imageXPositions.Length >= 3, "Expected three native image placement matrices.");
        Assert.InRange(imageXPositions[0], margin - 1D, margin + 1D);
        Assert.InRange(imageXPositions[1], margin + ((pageWidth - (2D * margin) - imageWidth) / 2D) - 1D, margin + ((pageWidth - (2D * margin) - imageWidth) / 2D) + 1D);
        Assert.InRange(imageXPositions[2], pageWidth - margin - imageWidth - 1D, pageWidth - margin - imageWidth + 1D);
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Exports_Loaded_Inline_Paragraph_Images() {
        OfficeIMO.Pdf.PdfConversionReport conversionReport;
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeLoadedInlineImage.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeLoadedInlineImage.pdf");
        string imagePath = Path.Combine(_directoryWithImages, "EvotecLogo.png");
        var options = new WordPdfExportOptions {
            IncludePageNumbers = false
        };

        using (WordDocument document = WordDocument.Create(docPath)) {
            WordParagraph paragraph = document.AddParagraph();
            paragraph.AddText("Before loaded image ");
            paragraph.AddImage(imagePath, OfficeIMO.OfficeLength.Pixels(48), OfficeIMO.OfficeLength.Pixels(48));
            paragraph.AddText(" after loaded image");
            document.Save();
        }

        using (WordDocument document = WordDocument.Load(docPath)) {
            conversionReport = (document.ConvertToPdfWithEvidence(options).Save(pdfPath)).Report;
        }

        Assert.DoesNotContain(conversionReport.Warnings, warning => warning.Code == "NativeBodyImageUnsupported");
        string pdfContent = PdfOperatorSearchText.From(File.ReadAllBytes(pdfPath));
        Assert.Contains("/Subtype /Image", pdfContent);

        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        string text = pdf.GetPage(1).Text;
        Assert.Contains("Before loaded image", text);
        Assert.Contains("after loaded image", text);
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Skips_Loaded_Corrupt_Png_Images() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeLoadedUnsupportedPng.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeLoadedUnsupportedPng.pdf");
        string imagePath = Path.Combine(_directoryWithImages, "EvotecLogo.png");
        var options = new WordPdfExportOptions {
            IncludePageNumbers = false
        };

        using (WordDocument document = WordDocument.Create(docPath)) {
            document.AddParagraph("Before unsupported image");
            document.AddParagraph().AddImage(imagePath, OfficeIMO.OfficeLength.Pixels(48), OfficeIMO.OfficeLength.Pixels(48));
            document.AddParagraph("After unsupported image");
            document.Save();
        }

        ReplaceFirstMainDocumentImagePart(docPath, CreateCorruptInterlacedPng());

        using (WordDocument document = WordDocument.Load(docPath)) {
            var result = document.ConvertToPdfWithEvidence(options);
            result.Save(pdfPath);
            Assert.Contains(result.Warnings, warning =>
                warning.Code == "NativeBodyImageUnsupported" &&
                warning.Message.Contains("PNG", StringComparison.OrdinalIgnoreCase));
        }
        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        string text = pdf.GetPage(1).Text;
        Assert.Contains("Before unsupported image", text);
        Assert.Contains("After unsupported image", text);
        // The picture is not drawn, but its 36pt line is kept, as Word keeps it.
        var words = pdf.GetPage(1).GetWords().ToList();
        double before = words.First(word => word.Text == "Before").BoundingBox.Bottom;
        double after = words.First(word => word.Text == "After").BoundingBox.Bottom;
        Assert.True(before - after > 36D, $"The gap between the lines is {before - after:0.##}pt.");
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Maps_Body_PictureControl_To_Image() {
        OfficeIMO.Pdf.PdfConversionReport conversionReport;
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativePictureControl.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativePictureControl.pdf");
        string imagePath = Path.Combine(_directoryWithImages, "EvotecLogo.png");
        var options = new WordPdfExportOptions {
            IncludePageNumbers = false
        };

        using (WordDocument document = WordDocument.Create(docPath)) {
            document.AddParagraph("Logo content control:");
            WordParagraph picture = document.AddParagraph();
            picture.Alignment = OfficeAlignment.Center;
            picture.AddPictureControl(imagePath, OfficeLength.Pixels(48), OfficeLength.Pixels(48), "Logo", "LogoTag");

            document.Save();
            conversionReport = (document.ConvertToPdfWithEvidence(options).Save(pdfPath)).Report;
        }

        Assert.DoesNotContain(conversionReport.Warnings, warning =>
            warning.Code == "native-body-content-control-unsupported" &&
            warning.Source == "body paragraph");

        string pdfContent = PdfOperatorSearchText.From(File.ReadAllBytes(pdfPath));
        Assert.Contains("/Subtype /Image", pdfContent);
        Assert.Contains("36 0 0 36", pdfContent);
    }

    [Fact]
    public void SaveAsPdf_ComplexFieldInstructionDoesNotEmitPictureControl() {
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfHiddenFieldPictureControl.pdf");
        string imagePath = Path.Combine(_directoryWithImages, "EvotecLogo.png");
        using (WordDocument document = WordDocument.Create()) {
            WordParagraph paragraph = document.AddParagraph();
            paragraph.AddPictureControl(imagePath, OfficeLength.Pixels(48), OfficeLength.Pixels(48));
            paragraph.Edit(p => {
                SdtRun control = p.Elements<SdtRun>().Single();
                control.Remove();
                p.Append(
                    new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }),
                    control,
                    new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }),
                    new Run(new Text("Visible")),
                    new Run(new FieldChar { FieldCharType = FieldCharValues.End }));
            });
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions { IncludePageNumbers = false });
        }

        string pdfContent = PdfOperatorSearchText.From(File.ReadAllBytes(pdfPath));
        Assert.DoesNotContain("/Subtype /Image", pdfContent);
        Assert.Contains("Visible", OfficeIMO.Pdf.PdfTextExtractor.ExtractAllText(pdfPath));
    }

    [Fact]
    public void SaveAsPdf_TableCellIncludesImageInsideVisibleTextBox() {
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfTableTextBoxImage.pdf");
        string imagePath = Path.Combine(_directoryWithImages, "EvotecLogo.png");
        using (WordDocument document = WordDocument.Create()) {
            WordParagraph cellParagraph = document.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0];
            WordTextBox textBox = cellParagraph.AddTextBox("Image box", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
            Assert.Single(textBox.Paragraphs).AddImage(imagePath, OfficeIMO.OfficeLength.Pixels(24), OfficeIMO.OfficeLength.Pixels(24));
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions { IncludePageNumbers = false });
        }

        Assert.Contains("/Subtype /Image", PdfOperatorSearchText.From(File.ReadAllBytes(pdfPath)));
    }

    [Fact]
    public void SaveAsPdf_PictureControlDoesNotEmitImageFromItsFieldInstruction() {
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfPictureControlFieldInstruction.pdf");
        string imagePath = Path.Combine(_directoryWithImages, "EvotecLogo.png");
        using (WordDocument document = WordDocument.Create()) {
            WordParagraph paragraph = document.AddParagraph();
            paragraph.AddPictureControl(imagePath, OfficeLength.Pixels(48), OfficeLength.Pixels(48));
            paragraph.Edit(p => {
                SdtRun control = p.Elements<SdtRun>().Single();
                SdtContentRun content = control.SdtContentRun!;
                Run imageRun = content.Elements<Run>().Single();
                imageRun.Remove();
                content.Append(
                    new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }),
                    imageRun,
                    new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }),
                    new Run(new Text("Visible")),
                    new Run(new FieldChar { FieldCharType = FieldCharValues.End }));
            });
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions { IncludePageNumbers = false });
        }

        Assert.DoesNotContain("/Subtype /Image", PdfOperatorSearchText.From(File.ReadAllBytes(pdfPath)));
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Maps_Table_Cell_PictureControl_To_Image() {
        OfficeIMO.Pdf.PdfConversionReport conversionReport;
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeTableCellPictureControl.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeTableCellPictureControl.pdf");
        string imagePath = Path.Combine(_directoryWithImages, "EvotecLogo.png");
        var options = new WordPdfExportOptions {
            IncludePageNumbers = false
        };

        using (WordDocument document = WordDocument.Create(docPath)) {
            WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
            table.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(7200) * 635)));
            table.ColumnWidths = new[] { 7200 }.ToList().Select(value => (WordTableWidth?)WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(value) * 635)))).ToList();
            WordParagraph paragraph = table.Rows[0].Cells[0].Paragraphs[0];
            paragraph.Text = "Logo content control in a table";
            paragraph.Alignment = OfficeAlignment.Center;
            paragraph.AddPictureControl(imagePath, OfficeLength.Pixels(48), OfficeLength.Pixels(48), "Cell Logo", "CellLogo");

            document.Save();
            conversionReport = (document.ConvertToPdfWithEvidence(options).Save(pdfPath)).Report;
        }

        Assert.DoesNotContain(conversionReport.Warnings, warning =>
            warning.Code == "native-body-content-control-unsupported" &&
            warning.Source == "body table");

        byte[] bytes = File.ReadAllBytes(pdfPath);
        string pdfContent = PdfOperatorSearchText.From(bytes);
        Assert.Contains("/Subtype /Image", pdfContent);
        Assert.Contains("36 0 0 36", pdfContent);

        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        Assert.Contains("Logo content control in a table", pdf.GetPage(1).Text);
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Bounds_Table_Cell_PictureControls_Per_Paragraph() {
        string imagePath = Path.Combine(_directoryWithImages, "EvotecLogo.png");
        using WordDocument document = WordDocument.Create();
        WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
        WordParagraph paragraph = table.Rows[0].Cells[0].Paragraphs[0];
        paragraph.AddPictureControl(imagePath, OfficeLength.Pixels(32), OfficeLength.Pixels(32), "First", "First");
        paragraph.AddPictureControl(imagePath, OfficeLength.Pixels(32), OfficeLength.Pixels(32), "Second", "Second");

        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => document.ConvertToPdfWithEvidence(
            new WordPdfExportOptions { MaxImagesPerParagraph = 1 }));
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Bounds_Ordinary_Table_Cell_Images_Per_Paragraph() {
        string imagePath = Path.Combine(_directoryWithImages, "EvotecLogo.png");
        using WordDocument document = WordDocument.Create();
        WordParagraph paragraph = document.AddTable(1, 1, WordTableStyle.TableGrid)
            .Rows[0].Cells[0].Paragraphs[0];
        paragraph.AddImage(imagePath, OfficeIMO.OfficeLength.Pixels(32), OfficeIMO.OfficeLength.Pixels(32));
        paragraph.AddText(" between ").AddImage(imagePath, OfficeIMO.OfficeLength.Pixels(32), OfficeIMO.OfficeLength.Pixels(32));

        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => document.ConvertToPdfWithEvidence(
            new WordPdfExportOptions { MaxImagesPerParagraph = 1 }));
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Bounds_Header_Images_Across_Runs() {
        string imagePath = Path.Combine(_directoryWithImages, "EvotecLogo.png");
        using WordDocument document = WordDocument.Create();
        _ = document.PageSetup.Header;
        WordParagraph paragraph = RequireSectionHeader(document, 0, HeaderFooterValues.Default).AddParagraph();
        paragraph.AddImage(imagePath, OfficeIMO.OfficeLength.Pixels(32), OfficeIMO.OfficeLength.Pixels(32));
        paragraph.AddText(" between ").AddImage(imagePath, OfficeIMO.OfficeLength.Pixels(32), OfficeIMO.OfficeLength.Pixels(32));
        document.AddParagraph("Body");

        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => document.ConvertToPdfWithEvidence(
            new WordPdfExportOptions { MaxImagesPerParagraph = 1 }));
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_FinalViewIgnoresDeletedTableCellImages() {
        string imagePath = Path.Combine(_directoryWithImages, "EvotecLogo.png");
        using WordDocument document = WordDocument.Create();
        WordParagraph paragraph = document.AddTable(1, 1, WordTableStyle.TableGrid)
            .Rows[0].Cells[0].Paragraphs[0];
        paragraph.AddImage(imagePath, OfficeIMO.OfficeLength.Pixels(32), OfficeIMO.OfficeLength.Pixels(32));
        WordParagraph deleted = paragraph.AddText("deleted");
        deleted.AddImage(imagePath, OfficeIMO.OfficeLength.Pixels(32), OfficeIMO.OfficeLength.Pixels(32));
        paragraph.Edit(p => {
            DocumentFormat.OpenXml.Wordprocessing.Run deletedRun = p.Elements<DocumentFormat.OpenXml.Wordprocessing.Run>()
                .Single(run => run.InnerText == "deleted");
            deletedRun.Remove();
            p.Append(new DocumentFormat.OpenXml.Wordprocessing.DeletedRun(deletedRun));
        });

        document.ConvertToPdfWithEvidence(new WordPdfExportOptions {
            MaxImagesPerParagraph = 1, Markup = WordPdfMarkupView.Final
        });
    }

    private static void ReplaceFirstMainDocumentImagePart(string docPath, byte[] bytes) {
        using WordprocessingDocument package = WordprocessingDocument.Open(docPath, true);
        ImagePart imagePart = package.MainDocumentPart!.ImageParts.First();
        using var stream = new MemoryStream(bytes);
        imagePart.FeedData(stream);
    }

    private static byte[] CreateCorruptInterlacedPng() {
        byte[] bytes = Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAYAAABytg0kAAAAEUlEQVR4nGP4z8DwH4QZYAwAR8oH+WdZbrcAAAAASUVORK5CYII=");
        bytes[28] = 1;
        WritePngHeaderCrc(bytes);
        return bytes;
    }

    private static void WritePngHeaderCrc(byte[] bytes) {
        uint crc = 0xFFFFFFFFU;
        for (int index = 12; index < 29; index++) {
            crc ^= bytes[index];
            for (int bit = 0; bit < 8; bit++) {
                crc = (crc & 1U) != 0 ? 0xEDB88320U ^ (crc >> 1) : crc >> 1;
            }
        }

        crc ^= 0xFFFFFFFFU;
        bytes[29] = (byte)(crc >> 24);
        bytes[30] = (byte)(crc >> 16);
        bytes[31] = (byte)(crc >> 8);
        bytes[32] = (byte)crc;
    }
}
