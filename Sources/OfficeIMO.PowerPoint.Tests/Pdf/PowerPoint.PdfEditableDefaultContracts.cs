using OfficeIMO.Pdf.PowerPoint;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.PowerPoint.Pdf;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Tests;

public sealed class PowerPointPdfEditableDefaultContracts {
    [Fact]
    public void DefaultEditableImportOmitsInvisibleTextAndReportsLoss() {
        byte[] pdf = BuildSingleStreamPdf(
            "BT /F1 12 Tf 72 720 Td (Visible text) Tj 3 Tr 0 -24 Td (Hidden OCR text) Tj 0 Tr ET");

        PdfPowerPointConversionResult result = PdfCore.PdfDocument.Load(pdf)
            .ConvertToPowerPointWithEvidence();

        Assert.Equal(PowerPointPdfImportMode.EditableContent, result.Report.Mode);
        PdfPowerPointEditablePageEntry page = Assert.Single(result.Report.EditablePages);
        Assert.True(page.OmittedTextCount >= 1);
        Assert.True(result.HasLoss);
        Assert.Contains(result.Warnings, warning =>
            warning.Code == "pdf-text-not-reconstructed" &&
            warning.Details.TryGetValue("Disposition", out string? disposition) &&
            disposition == "Omitted");
        Assert.ThrowsAny<OfficeConversionException>(() => result.ThrowIfLoss());

        using var presentation = new MemoryStream();
        using (result.Value) result.Value.Save(presentation);
        using PresentationDocument package = PresentationDocument.Open(new MemoryStream(presentation.ToArray()), false);
        string[] text = package.PresentationPart!.SlideParts
            .SelectMany(part => part.Slide.Descendants<A.Text>())
            .Select(value => value.Text ?? string.Empty)
            .ToArray();
        Assert.Contains(text, value => value.Contains("Visible text", StringComparison.Ordinal));
        Assert.DoesNotContain(text, value => value.Contains("Hidden OCR text", StringComparison.Ordinal));
    }

    [Fact]
    public void TitleWrappedParagraphListAndLinksBecomeNativeSlideText() {
        byte[] pdf = PdfCore.PdfDocument.Create(new PdfCore.PdfCreateOptions {
                PageSetup = { Size = new OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(400), OfficeIMO.OfficeLength.Points(300)) }
            })
            .H1("Quarterly plan")
            .Paragraph(paragraph => paragraph.AddText("The first delivery covers every region that asked for it, and the second delivery follows once the review of the first one has closed."))
            .Bullets(new[] { "Confirm the dates", "Book the venue" })
            .Paragraph(paragraph => paragraph.AddHyperlink("Read the guide", "https://example.org/guide"))
            .ToBytes();

        PdfPowerPointConversionResult result = PdfCore.PdfDocument.Load(pdf).ConvertToPowerPointWithEvidence();
        using var stream = new MemoryStream();
        using (result.Value) result.Value.Save(stream);
        using PresentationDocument package = PresentationDocument.Open(new MemoryStream(stream.ToArray()), false);
        SlidePart slide = Assert.Single(package.PresentationPart!.SlideParts);
        A.Paragraph[] paragraphs = slide.Slide!.Descendants<A.Paragraph>().Where(static paragraph => paragraph.InnerText.Length > 0).ToArray();

        Assert.Equal(new[] {
            "Quarterly plan",
            "The first delivery covers every region that asked for it, and the second delivery follows once the review of the first one has closed.",
            "Confirm the dates",
            "Book the venue",
            "Read the guide"
        }, paragraphs.Select(static paragraph => paragraph.InnerText));
        P.Shape title = Assert.Single(slide.Slide.Descendants<P.Shape>(), static shape =>
            shape.NonVisualShapeProperties?.ApplicationNonVisualDrawingProperties?.PlaceholderShape?.Type?.Value == P.PlaceholderValues.Title);
        Assert.Equal("Quarterly plan", title.TextBody!.InnerText);
        Assert.All(paragraphs.Skip(2).Take(2), static paragraph => Assert.NotNull(paragraph.ParagraphProperties?.GetFirstChild<A.CharacterBullet>()));
        Assert.Equal("https://example.org/guide", Assert.Single(slide.HyperlinkRelationships).Uri.OriginalString);
        Assert.Empty(new DocumentFormat.OpenXml.Validation.OpenXmlValidator().Validate(package));
    }

    [Theory]
    [InlineData(null, 400, 1)]
    [InlineData(false, 720, 1.8)]
    public void SourcePageSizeIsKeptUnlessTurnedOff(bool? keepSourcePageSize, double expectedWidth, double expectedScale) {
        byte[] pdf = PdfCore.PdfDocument.Create(new PdfCore.PdfCreateOptions {
                PageSetup = { Size = new OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(400), OfficeIMO.OfficeLength.Points(300)) },
                DefaultFontSize = OfficeIMO.OfficeLength.Points(20)
            })
            .Paragraph(paragraph => paragraph.AddText("Twenty points"))
            .ToBytes();
        var options = new PdfPowerPointExportOptions();
        if (keepSourcePageSize.HasValue) options.KeepSourcePageSize = keepSourcePageSize.Value;

        using OfficeIMO.PowerPoint.PowerPointDocument presentation = PdfCore.PdfDocument.Load(pdf).ToPowerPoint(options);

        Assert.Equal(expectedWidth, presentation.SlideSize.Width.ToPoints(), 1);
        double size = presentation.Slides[0].TextBoxes.SelectMany(static box => box.Paragraphs).SelectMany(static paragraph => paragraph.Runs)
            .First(static run => run.Text.Contains("Twenty", StringComparison.Ordinal)).FontSize!.Value.ToPoints();
        Assert.Equal(20D * expectedScale, size, 1);
    }

    [Fact]
    public void DefaultEditableImportOmitsTextOutsideThePageBoundary() {
        byte[] pdf = BuildSingleStreamPdf(
            "BT /F1 12 Tf 72 720 Td (Visible text) Tj 650 0 Td (Off-page secret) Tj ET");

        PdfPowerPointConversionResult result = PdfCore.PdfDocument.Load(pdf)
            .ConvertToPowerPointWithEvidence();

        using var presentation = new MemoryStream();
        using (result.Value) result.Value.Save(presentation);
        using PresentationDocument package = PresentationDocument.Open(new MemoryStream(presentation.ToArray()), false);
        string[] text = package.PresentationPart!.SlideParts
            .SelectMany(part => part.Slide.Descendants<A.Text>())
            .Select(value => value.Text ?? string.Empty)
            .ToArray();
        Assert.Contains(text, value => value.Contains("Visible text", StringComparison.Ordinal));
        Assert.DoesNotContain(text, value => value.Contains("Off-page secret", StringComparison.Ordinal));
        Assert.Contains(result.Warnings, warning => warning.Code == "pdf-text-not-reconstructed");
    }

    [Fact]
    public void DefaultEditableImportOmitsFullyTransparentText() {
        byte[] pdf = BuildSingleStreamPdf(
            "BT /F1 12 Tf 72 720 Td (Visible text) Tj ET q /GS0 gs BT /F1 12 Tf 72 690 Td (Transparent secret) Tj ET Q",
            includeTransparentState: true);

        PdfPowerPointConversionResult result = PdfCore.PdfDocument.Load(pdf)
            .ConvertToPowerPointWithEvidence();

        using var presentation = new MemoryStream();
        using (result.Value) result.Value.Save(presentation);
        using PresentationDocument package = PresentationDocument.Open(new MemoryStream(presentation.ToArray()), false);
        string[] text = package.PresentationPart!.SlideParts
            .SelectMany(part => part.Slide.Descendants<A.Text>())
            .Select(value => value.Text ?? string.Empty)
            .ToArray();
        Assert.Contains(text, value => value.Contains("Visible text", StringComparison.Ordinal));
        Assert.DoesNotContain(text, value => value.Contains("Transparent secret", StringComparison.Ordinal));
    }

    [Fact]
    public void DefaultEditableImportDoesNotExposeInvisibleTableCellText() {
        byte[] pdf = BuildSingleStreamPdf(string.Join("\n", new[] {
            "BT /F1 10 Tf",
            "50 700 Td (Name) Tj 100 0 Td (Value) Tj 100 0 Td (Status) Tj",
            "-200 -20 Td (Alpha) Tj 100 0 Td (42) Tj 100 0 Td (Ready) Tj",
            "-200 -20 Td (Beta) Tj 100 0 Td 3 Tr (Hidden table OCR) Tj 0 Tr 100 0 Td (Pending) Tj",
            "-200 -20 Td (Gamma) Tj 100 0 Td (84) Tj 100 0 Td (Done) Tj",
            "ET"
        }));

        PdfPowerPointConversionResult result = PdfCore.PdfDocument.Load(pdf)
            .ConvertToPowerPointWithEvidence();

        Assert.Equal(PowerPointPdfImportMode.EditableContent, result.Report.Mode);
        Assert.True(result.HasLoss);
        Assert.Contains(result.Warnings, warning => warning.Code == "pdf-text-not-reconstructed");
        Assert.ThrowsAny<OfficeConversionException>(() => result.ThrowIfLoss());

        using var presentation = new MemoryStream();
        using (result.Value) result.Value.Save(presentation);
        using PresentationDocument package = PresentationDocument.Open(new MemoryStream(presentation.ToArray()), false);
        string[] text = package.PresentationPart!.SlideParts
            .SelectMany(part => part.Slide.Descendants<A.Text>())
            .Select(value => value.Text ?? string.Empty)
            .ToArray();
        Assert.Contains(text, value => value.Contains("Alpha", StringComparison.Ordinal));
        Assert.DoesNotContain(text, value => value.Contains("Hidden table OCR", StringComparison.Ordinal));
    }

    [Fact]
    public void DefaultEditableImportPreservesTableTextInsideTightProducerClip() {
        byte[] pdf = BuildSingleStreamPdf(string.Join("\n", new[] {
            "BT /F1 10 Tf",
            "50 700 Td (Name) Tj 100 0 Td (Value) Tj 100 0 Td (Status) Tj",
            "-200 -20 Td (Alpha) Tj 100 0 Td (42) Tj 100 0 Td (Ready) Tj",
            "ET",
            "q 45 655 310 14 re W n",
            "BT /F1 10 Tf 50 660 Td (Beta) Tj 100 0 Td (64) Tj 100 0 Td (Pending) Tj ET",
            "Q",
            "BT /F1 10 Tf 50 640 Td (Gamma) Tj 100 0 Td (84) Tj 100 0 Td (Done) Tj ET"
        }));

        PdfPowerPointConversionResult result = PdfCore.PdfDocument.Load(pdf)
            .ConvertToPowerPointWithEvidence();

        using var presentation = new MemoryStream();
        using (result.Value) result.Value.Save(presentation);
        using PresentationDocument package = PresentationDocument.Open(new MemoryStream(presentation.ToArray()), false);
        Assert.NotEmpty(package.PresentationPart!.SlideParts.SelectMany(part => part.Slide.Descendants<A.Table>()));
        string[] text = package.PresentationPart.SlideParts
            .SelectMany(part => part.Slide.Descendants<A.Text>())
            .Select(value => value.Text ?? string.Empty)
            .ToArray();
        Assert.Contains(text, value => value.Contains("Beta", StringComparison.Ordinal));
        Assert.Contains(text, value => value.Contains("64", StringComparison.Ordinal));
    }

    [Fact]
    public void DefaultEditableImportDoesNotExposePartiallyClippedTableCellText() {
        byte[] pdf = BuildSingleStreamPdf(string.Join("\n", new[] {
            "BT /F1 10 Tf",
            "50 700 Td (Name) Tj 100 0 Td (Value) Tj 100 0 Td (Status) Tj",
            "-200 -20 Td (Alpha) Tj 100 0 Td (42) Tj 100 0 Td (Ready) Tj",
            "ET",
            "q 0 0 175 792 re W n",
            "BT /F1 10 Tf 50 660 Td (Beta) Tj 100 0 Td (Clipped table text) Tj 100 0 Td (Pending) Tj ET",
            "Q",
            "BT /F1 10 Tf 50 640 Td (Gamma) Tj 100 0 Td (84) Tj 100 0 Td (Done) Tj ET"
        }));

        PdfPowerPointConversionResult result = PdfCore.PdfDocument.Load(pdf)
            .ConvertToPowerPointWithEvidence();

        Assert.True(result.HasLoss);
        Assert.Contains(result.Warnings, warning => warning.Code == "pdf-text-not-reconstructed");
        Assert.ThrowsAny<OfficeConversionException>(() => result.ThrowIfLoss());

        using var presentation = new MemoryStream();
        using (result.Value) result.Value.Save(presentation);
        using PresentationDocument package = PresentationDocument.Open(new MemoryStream(presentation.ToArray()), false);
        string[] text = package.PresentationPart!.SlideParts
            .SelectMany(part => part.Slide.Descendants<A.Text>())
            .Select(value => value.Text ?? string.Empty)
            .ToArray();
        Assert.Contains(text, value => value.Contains("Alpha", StringComparison.Ordinal));
        Assert.DoesNotContain(text, value => value.Contains("Clipped table text", StringComparison.Ordinal));
    }

    [Fact]
    public void DefaultEditableImportTreatsOmittedInteractiveContentAsLoss() {
        byte[] pdf = PdfCore.PdfDocument.Create()
            .H1("Approval")
            .TextField("Decision", width: global::OfficeIMO.OfficeLength.Points(140), value: "Ready")
            .ToBytes();

        PdfPowerPointConversionResult result = PdfCore.PdfDocument.Load(pdf)
            .ConvertToPowerPointWithEvidence();

        Assert.True(result.Report.HasOmittedPageContent);
        Assert.True(result.HasLoss);
        Assert.Contains(result.Warnings, warning =>
            warning.Code == "pdf-forms-not-reconstructed" &&
            warning.Details.TryGetValue("Disposition", out string? disposition) &&
            disposition == "Omitted");
        Assert.ThrowsAny<OfficeConversionException>(() => result.ThrowIfLoss());
        result.Value.Dispose();
    }

    [Fact]
    public void LogicalPdfAutoProfileResolvesToEditableTablesForNullAndDefaultOptions() {
        byte[] pdf = PdfCore.PdfDocument.Create(new PdfCore.PdfCreateOptions {
                PageSetup = {
                    Size = new global::OfficeIMO.OfficePageSize(global::OfficeIMO.OfficeLength.Points(420), global::OfficeIMO.OfficeLength.Points(360)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(36), Right = global::OfficeIMO.OfficeLength.Points(36), Top = global::OfficeIMO.OfficeLength.Points(36), Bottom = global::OfficeIMO.OfficeLength.Points(36) }
                },
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
            })
            .Table(new[] {
                new[] { "Metric", "Value", "Status" },
                new[] { "Ready", "Yes", "Current" },
                new[] { "Loss", "Reported", "Current" }
            }, style: new PdfCore.PdfTableStyle {
                ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(120) },
                HeaderRowCount = 1,
                CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(6),
                CellPaddingRight = global::OfficeIMO.OfficeLength.Points(6),
                CellPaddingTop = global::OfficeIMO.OfficeLength.Points(4),
                CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(4)
            })
            .ToBytes();
        PdfCore.PdfDocumentReadResult logical = PdfCore.PdfDocumentReadResult.Load(
            pdf,
            new PdfCore.PdfTextLayoutOptions { ForceSingleColumn = true });

        PdfPowerPointConversionResult implicitResult = logical.ConvertToPowerPointWithEvidence();
        PdfPowerPointConversionResult explicitDefaultResult = logical.ConvertToPowerPointWithEvidence(
            new PdfPowerPointExportOptions());

        Assert.Equal(PowerPointPdfImportMode.EditableTables, implicitResult.Report.Mode);
        Assert.Equal(PowerPointPdfImportMode.EditableTables, explicitDefaultResult.Report.Mode);
        Assert.Single(implicitResult.Report.TableEntries);
        Assert.Single(explicitDefaultResult.Report.TableEntries);
        implicitResult.Value.Dispose();
        explicitDefaultResult.Value.Dispose();
    }

    private static byte[] BuildSingleStreamPdf(string streamContent, bool includeTransparentState = false) {
        streamContent = streamContent.TrimEnd('\n');
        int streamLength = Encoding.ASCII.GetByteCount(streamContent);
        string pdf = string.Join("\n", new[] {
            "%PDF-1.4",
            "1 0 obj",
            "<< /Type /Catalog /Pages 2 0 R >>",
            "endobj",
            "2 0 obj",
            "<< /Type /Pages /Count 1 /Kids [3 0 R] /MediaBox [0 0 612 792] >>",
            "endobj",
            "3 0 obj",
            "<< /Type /Page /Parent 2 0 R /Resources << /Font << /F1 4 0 R >>" +
                (includeTransparentState ? " /ExtGState << /GS0 6 0 R >>" : string.Empty) + " >> /Contents 5 0 R >>",
            "endobj",
            "4 0 obj",
            "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
            "endobj",
            "5 0 obj",
            $"<< /Length {streamLength} >>",
            "stream",
            streamContent,
            "endstream",
            "endobj",
            includeTransparentState ? "6 0 obj << /Type /ExtGState /ca 0 >> endobj" : string.Empty,
            "trailer",
            "<< /Root 1 0 R >>",
            "%%EOF"
        }) + "\n";
        return Encoding.ASCII.GetBytes(pdf);
    }
}
