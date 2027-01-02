using OfficeIMO.Pdf.Word;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Drawing;
using OfficeIMO.Tests.Pdf;
using OfficeIMO.Word.Pdf;
using System.Text;
using Xunit;
using PdfCore = OfficeIMO.Pdf;
using OfficeWordDocument = OfficeIMO.Word.WordDocument;
using OfficeIMO.Pdf;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void PdfSemanticImport_PreservesLogicalRunColorSizeAndFontStyle() {
        byte[] pdf = PdfCore.PdfDocument.Create()
            .Paragraph(paragraph => {
                paragraph.AddText("Bold red").Bold().Color(global::OfficeIMO.OfficeColor.FromRgb(255, 0, 0)).FontSize(global::OfficeIMO.OfficeLength.Points(14));
                paragraph.AddText(" italic blue").Italic().Color(global::OfficeIMO.OfficeColor.FromRgb(0, 0, 255)).FontSize(global::OfficeIMO.OfficeLength.Points(9));
            })
            .ToBytes();

        using OfficeWordDocument imported = (LoadSemanticPdf(pdf).ConvertToWordWithEvidence()).Value;
        using WordprocessingDocument package = WordprocessingDocument.Open(
            new MemoryStream(imported.ToBytes()),
            false);
        Body body = GetPdfSemanticBody(package);

        Run red = body.Descendants<Run>().First(run =>
            run.RunProperties?.Color?.Val?.Value == "FF0000" &&
            ReadRunText(run).Contains("Bold red", StringComparison.Ordinal));
        Assert.Contains("Bold red", ReadRunText(red), StringComparison.Ordinal);
        Assert.NotNull(red.RunProperties?.Bold);
        Assert.Equal("FF0000", red.RunProperties?.Color?.Val?.Value);
        Assert.Equal("28", red.RunProperties?.FontSize?.Val?.Value);

        Run blue = body.Descendants<Run>().First(run =>
            run.RunProperties?.Color?.Val?.Value == "0000FF" &&
            ReadRunText(run).Contains("italic blue", StringComparison.Ordinal));
        Assert.Contains("italic blue", ReadRunText(blue), StringComparison.Ordinal);
        Assert.NotNull(blue.RunProperties?.Italic);
        Assert.Equal("0000FF", blue.RunProperties?.Color?.Val?.Value);
        Assert.Equal("18", blue.RunProperties?.FontSize?.Val?.Value);
    }

    [Fact]
    public void PdfSemanticImport_KeepsTheChosenAndTypedValuesOfListFields() {
        byte[] pdf = PdfCore.PdfDocument.Create()
            .ChoiceField("status", new[] { "Draft", "Approved" }, value: "Approved")
            .ChoiceField("typed", new[] { "Draft", "Approved" }, value: "On hold", style: new PdfCore.PdfFormFieldStyle { IsEditableChoice = true })
            .MultiSelectChoiceField("several", new[] { "North", "South", "West" }, new[] { "North", "West" })
            .ToBytes();

        using OfficeWordDocument imported = LoadSemanticPdf(pdf).ConvertToWordWithEvidence().Value;
        using WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(imported.ToBytes()), false);
        string TextOf(string tag) => GetPdfSemanticBody(package).Descendants<SdtElement>()
            .Single(control => control.SdtProperties?.GetFirstChild<Tag>()?.Val?.Value == tag).InnerText;

        Assert.Equal("Approved", TextOf("status"));
        Assert.Equal("On hold", TextOf("typed"));
        Assert.Equal("North, West", TextOf("several"));
    }

    [Fact]
    public void PdfSemanticImport_PreservesStyledListRunsWithoutRepeatingMarker() {
        byte[] pdf = PdfCore.PdfDocument.Create()
            .Paragraph(paragraph => {
                paragraph.AddText("\u2022 ");
                paragraph.AddText("Bold red").Bold().Color(global::OfficeIMO.OfficeColor.FromRgb(255, 0, 0));
                paragraph.AddText(" italic blue").Italic().Color(global::OfficeIMO.OfficeColor.FromRgb(0, 0, 255));
            })
            .ToBytes();
        PdfCore.PdfDocumentReadResult logical = LoadSemanticPdf(pdf);
        PdfCore.PdfLogicalListItem logicalItem = Assert.Single(logical.ListItems);
        Assert.Equal("Bold red italic blue", logicalItem.Text);
        Assert.Equal(logicalItem.Text, string.Concat(logicalItem.Runs.Select(run => run.Text)));

        using OfficeWordDocument imported = (logical.ConvertToWordWithEvidence()).Value;
        using WordprocessingDocument package = WordprocessingDocument.Open(
            new MemoryStream(imported.ToBytes()),
            false);
        Paragraph listItem = Assert.Single(GetPdfSemanticBody(package).Elements<Paragraph>());
        Assert.Equal("Bold red italic blue", ReadParagraphText(listItem));
        Assert.NotNull(listItem.ParagraphProperties?.NumberingProperties);
        Assert.Contains(listItem.Descendants<Run>(), run =>
            ReadRunText(run).Contains("Bold red", StringComparison.Ordinal) &&
            run.RunProperties?.Bold != null &&
            run.RunProperties?.Color?.Val?.Value == "FF0000");
        Assert.Contains(listItem.Descendants<Run>(), run =>
            ReadRunText(run).Contains("italic blue", StringComparison.Ordinal) &&
            run.RunProperties?.Italic != null &&
            run.RunProperties?.Color?.Val?.Value == "0000FF");
    }

    [Fact]
    public void PdfSemanticImport_PreservesClassifiedHeaderFooterCaptionAndBottomText() {
        byte[] pdf = PdfCore.PdfDocument.Create(new PdfCore.PdfCreateOptions {
                PageSetup = {
                    Size = new global::OfficeIMO.OfficePageSize(global::OfficeIMO.OfficeLength.Points(320), global::OfficeIMO.OfficeLength.Points(450)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(36), Right = global::OfficeIMO.OfficeLength.Points(36), Top = global::OfficeIMO.OfficeLength.Points(42), Bottom = global::OfficeIMO.OfficeLength.Points(42) }
                },
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(11)
            })
            .Header(header => header.Alignment(global::OfficeIMO.OfficeAlignment.Left).Text("Import header {page}/{pages}"))
            .Footer(footer => footer.Alignment(global::OfficeIMO.OfficeAlignment.Center).Text("Import footer {page}"))
            .Canvas(canvas => canvas
                .Image(PdfPngTestImages.CreateRgbPng(30, 90, 180), global::OfficeIMO.OfficeLength.Points(36D), global::OfficeIMO.OfficeLength.Points(120D), global::OfficeIMO.OfficeLength.Points(120D), global::OfficeIMO.OfficeLength.Points(60D), altText: "Data visualization")
                .Text("Kort beskrivning", global::OfficeIMO.OfficeLength.Points(36D), global::OfficeIMO.OfficeLength.Points(184D), global::OfficeIMO.OfficeLength.Points(120D), global::OfficeIMO.OfficeLength.Points(18D), fontSize: global::OfficeIMO.OfficeLength.Points(9D)))
            .Canvas(canvas => canvas.Text("1 Bottom annotation", global::OfficeIMO.OfficeLength.Points(36D), global::OfficeIMO.OfficeLength.Points(415D), global::OfficeIMO.OfficeLength.Points(220D), global::OfficeIMO.OfficeLength.Points(18D), fontSize: global::OfficeIMO.OfficeLength.Points(7D)))
            .PageBreak()
            .Paragraph(paragraph => paragraph.AddText("Second page body."))
            .PageBreak()
            .Paragraph(paragraph => paragraph.AddText("Third page body."))
            .ToBytes();
        PdfCore.PdfDocumentReadResult logical = LoadSemanticPdf(pdf);

        Assert.NotEmpty(logical.Pages.SelectMany(static page => page.Headers));
        Assert.NotEmpty(logical.Pages.SelectMany(static page => page.Footers));
        Assert.True(
            logical.Pages.SelectMany(static page => page.Captions).Any(block => block.Text.Contains("Kort beskrivning", StringComparison.Ordinal)),
            string.Join(" | ", logical.Pages.SelectMany(static page => page.Captions).Select(static block => block.Text)));
        Assert.Contains(
            logical.Pages.SelectMany(static page => page.TextBlocks),
            block => block.Kind == PdfCore.PdfLogicalElementKind.TextBlock &&
                block.Text.Contains("Bottom annotation", StringComparison.Ordinal));

        using OfficeWordDocument imported = (logical.ConvertToWordWithEvidence()).Value;
        using WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(imported.ToBytes()), false);
        string importedText = string.Join("\n", GetPdfSemanticBody(package)
            .Elements<Paragraph>()
            .Select(ReadParagraphText));

        Header header = Assert.Single(package.MainDocumentPart!.HeaderParts).Header!;
        Footer footer = Assert.Single(package.MainDocumentPart!.FooterParts).Footer!;
        Assert.StartsWith("Import header", header.InnerText, StringComparison.Ordinal);
        Assert.StartsWith("Import footer", footer.InnerText, StringComparison.Ordinal);
        Assert.DoesNotContain("Import header", importedText, StringComparison.Ordinal);
        Assert.DoesNotContain("Import footer", importedText, StringComparison.Ordinal);
        Assert.Contains("Kort beskrivning", importedText, StringComparison.Ordinal);
        Assert.Contains("1 Bottom annotation", importedText, StringComparison.Ordinal);
    }

    [Fact]
    public void PdfSemanticImport_ResultsKeepDiagnosticsScopedToEachConversion() {
        byte[] imagePdf = PdfCore.PdfDocument.Create()
            .Image(PdfPngTestImages.CreateRgbPng(1, 1), 24, 24, altText: "Operation-scoped image")
            .ToBytes();
        byte[] textPdf = PdfCore.PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddText("A clean second conversion."))
            .ToBytes();
        var options = new PdfWordExportOptions();

        PdfWordConversionResult first = LoadSemanticPdf(imagePdf).ConvertToWordWithEvidence(options);
        using OfficeWordDocument firstDocument = first.Value;
        Assert.Contains(first.Report.Warnings, warning => warning.Code == "pdf-image-embedded");

        PdfWordConversionResult second = LoadSemanticPdf(textPdf).ConvertToWordWithEvidence(options);
        using OfficeWordDocument secondDocument = second.Value;

        Assert.DoesNotContain(second.Report.Warnings, warning => warning.Code == "pdf-image-embedded");
        Assert.Contains(first.Report.Warnings, warning => warning.Code == "pdf-image-embedded");
    }

    private static string ReadRunText(Run run) =>
        string.Concat(run.Descendants<Text>().Select(text => text.Text));

    [Fact]
    public void PdfSemanticImport_SaveAsWord_ImportsEditableDocumentStructure() {
        PdfDocument pdfWithInfo = PdfCore.PdfDocument.Create(new PdfCore.PdfCreateOptions {
                CreateOutlineFromHeadings = true,
                PageSetup = {
                    Size = new global::OfficeIMO.OfficePageSize(global::OfficeIMO.OfficeLength.Points(420), global::OfficeIMO.OfficeLength.Points(360)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(36), Right = global::OfficeIMO.OfficeLength.Points(36), Top = global::OfficeIMO.OfficeLength.Points(36), Bottom = global::OfficeIMO.OfficeLength.Points(36) }
                },
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
            });
        pdfWithInfo.UpdateProperties(new PdfDocumentProperties { Title = "PDF semantic Word import", Author = "OfficeIMO", Subject = "Editable import", Keywords = "pdf,word,semantic" });
        byte[] pdf = pdfWithInfo.H1("PDF Semantic Import", linkUri: "https://example.com/pdf-semantic-import", linkContents: "PDF Semantic Import")
            .Paragraph(paragraph => paragraph.AddText("Logical paragraph survives as editable Word text."))
            .Bullets(new[] { "Editable bullet item" })
            .Table(new[] {
                new[] { "Code", "Name", "Qty" },
                new[] { "A-100", "Alpha", "2" },
                new[] { "B-200", "Beta", "14" }
            }, style: new PdfCore.PdfTableStyle {
                ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(70), global::OfficeIMO.OfficeLength.Points(170), global::OfficeIMO.OfficeLength.Points(60) },
                HeaderRowCount = 1,
                CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(6),
                CellPaddingRight = global::OfficeIMO.OfficeLength.Points(6),
                CellPaddingTop = global::OfficeIMO.OfficeLength.Points(4),
                CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(4)
            })
            .Image(PdfPngTestImages.CreateRgbPng(1, 1), 24, 24, altText: "Semantic import pixel")
            .PageBreak()
            .H1("Second Page")
            .TextField("Approval", width: global::OfficeIMO.OfficeLength.Points(120), value: "Ready")
            .ToBytes();
        var options = new PdfWordExportOptions();

        PdfWordConversionResult conversion = LoadSemanticPdf(pdf).ConvertToWordWithEvidence(options);
        using OfficeWordDocument importedDocument = conversion.Value;
        using var document = new MemoryStream();
        importedDocument.Save(document);

        Assert.Contains(conversion.Report.Warnings, warning => warning.Code == "pdf-image-embedded");
        Assert.DoesNotContain(conversion.Report.Warnings, warning => warning.Code == "pdf-image-placeholder");
        Assert.Contains(conversion.Report.Warnings, warning => warning.Code == "pdf-form-widget-placeholder");
        Assert.Contains(conversion.Report.Warnings, warning => warning.Code == "pdf-uri-link-reconstructed");
        Assert.Contains(conversion.Report.Warnings, warning => warning.Code == "pdf-outline-hierarchy-not-reconstructed");
        Assert.Contains(conversion.Report.Warnings, warning =>
            warning.Code == "pdf-vector-graphics-reconstructed-semantically" &&
            warning.Severity == OfficeDiagnosticSeverity.Warning &&
            warning.Details.TryGetValue("UnrepresentedVectorPrimitiveCount", out string? count) &&
            int.Parse(count, System.Globalization.CultureInfo.InvariantCulture) > 0);
        Assert.DoesNotContain(conversion.Report.Warnings, warning => warning.Code == "pdf-link-annotation-not-reconstructed");

        using WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(document.ToArray()), false);
        Assert.Empty(new OpenXmlValidator().Validate(package).ToList());
        Assert.Equal("PDF semantic Word import", package.PackageProperties.Title);
        Assert.Equal("OfficeIMO", package.PackageProperties.Creator);
        Assert.Equal("Editable import", package.PackageProperties.Subject);
        Assert.Equal("pdf,word,semantic", package.PackageProperties.Keywords);

        Body body = GetPdfSemanticBody(package);
        Hyperlink headingLink = Assert.Single(body.Descendants<Hyperlink>(), link => ReadHyperlinkText(link) == "PDF Semantic Import");
        HyperlinkRelationship relationship = Assert.Single(package.MainDocumentPart!.HyperlinkRelationships, item => item.Id == headingLink.Id);
        Assert.Equal(new Uri("https://example.com/pdf-semantic-import"), relationship.Uri);
        Assert.Single(package.MainDocumentPart.ImageParts);
        Assert.NotEmpty(body.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>());
        Assert.Contains(body.Descendants<Text>(), text => text.Text == "PDF Semantic Import");
        Assert.Contains(body.Descendants<Text>(), text => text.Text == "Logical paragraph survives as editable Word text.");
        Assert.Contains(body.Descendants<Text>(), text => text.Text == "Editable bullet item");
        Assert.Contains(body.Descendants<Text>(), text => text.Text == "Second Page");
        Assert.DoesNotContain(body.Descendants<Text>(), text => text.Text.Contains("[PDF image: page 1", StringComparison.Ordinal));
        SdtRun approval = Assert.Single(body.Descendants<SdtRun>(), control =>
            control.SdtProperties?.GetFirstChild<Tag>()?.Val?.Value == "Approval");
        Assert.Equal("Approval", approval.SdtProperties?.GetFirstChild<SdtAlias>()?.Val?.Value);
        Assert.Equal("Ready", string.Concat(approval.Descendants<Text>().Select(text => text.Text)));
        Assert.Equal(2, body.Descendants<SectionProperties>().Count());

        Paragraph heading = Assert.Single(body.Elements<Paragraph>(), paragraph => ReadParagraphText(paragraph) == "PDF Semantic Import");
        Assert.Equal("Heading1", heading.ParagraphProperties?.ParagraphStyleId?.Val?.Value);

        Paragraph listItem = Assert.Single(body.Elements<Paragraph>(), paragraph => ReadParagraphText(paragraph) == "Editable bullet item");
        Assert.NotNull(listItem.ParagraphProperties?.NumberingProperties);

        Table table = Assert.Single(body.Descendants<Table>());
        List<TableRow> rows = table.Elements<TableRow>().ToList();
        Assert.Equal(3, rows.Count);
        Assert.NotNull(rows[0].TableRowProperties?.GetFirstChild<TableHeader>());
        Assert.Equal(new[] { "Code", "Name", "Qty" }, ReadPdfSemanticRowText(rows[0]));
        Assert.Equal(new[] { "A-100", "Alpha", "2" }, ReadPdfSemanticRowText(rows[1]));
        Assert.Equal(new[] { "B-200", "Beta", "14" }, ReadPdfSemanticRowText(rows[2]));
        Assert.Equal(JustificationValues.Right, ReadPdfSemanticCellAlignment(rows[1], 2));
    }

    [Fact]
    public void PdfSemanticImport_OmittedVectorArtworkIsReportedAsLoss() {
        var shape = OfficeShape.Rectangle(60D, 20D);
        shape.FillColor = OfficeColor.Blue;
        byte[] pdf = PdfCore.PdfDocument.Create(new PdfCore.PdfCreateOptions {
                PageSetup = {
                    Size = new global::OfficeIMO.OfficePageSize(global::OfficeIMO.OfficeLength.Points(240), global::OfficeIMO.OfficeLength.Points(160)),
                    Margins = { Top = global::OfficeIMO.OfficeLength.Points(20), Bottom = global::OfficeIMO.OfficeLength.Points(20), Left = global::OfficeIMO.OfficeLength.Points(20), Right = global::OfficeIMO.OfficeLength.Points(20) }
                }
            })
            .Table(new[] {
                new[] { "Code", "Value" },
                new[] { "A", "1" }
            }, style: new PdfCore.PdfTableStyle {
                HeaderRowCount = 1,
                ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(60D), global::OfficeIMO.OfficeLength.Points(60D) }
            })
            .Canvas(canvas => canvas.Shape(shape, global::OfficeIMO.OfficeLength.Points(165D), global::OfficeIMO.OfficeLength.Points(140D)))
            .ToBytes();

        PdfWordConversionResult conversion = LoadSemanticPdf(pdf).ConvertToWordWithEvidence(new PdfWordExportOptions());
        using OfficeWordDocument importedDocument = conversion.Value;

        Assert.Contains(conversion.Report.Warnings, warning =>
            warning.Code == "pdf-vector-graphics-reconstructed-semantically" &&
            warning.Severity == OfficeDiagnosticSeverity.Warning &&
            warning.Details.TryGetValue("UnrepresentedVectorPrimitiveCount", out string? count) &&
            int.Parse(count, System.Globalization.CultureInfo.InvariantCulture) > 0);
        Assert.True(conversion.HasLoss);
        Assert.ThrowsAny<OfficeConversionException>(() => conversion.Report.ThrowIfLoss());
    }

    [Fact]
    public void PdfSemanticImport_PureDetectedTableBordersAreRepresentedSemantics() {
        byte[] pdf = PdfCore.PdfDocument.Create(new PdfCore.PdfCreateOptions { BackgroundColor = null })
            .Table(new[] {
                new[] { "Code", "Value" },
                new[] { "A", "1" },
                new[] { "B", "2" }
            }, style: new PdfCore.PdfTableStyle {
                HeaderRowCount = 1,
                HeaderFill = null,
                BandedRowFill = null,
                FooterFill = null,
                ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(60D), global::OfficeIMO.OfficeLength.Points(60D) }
            })
            .ToBytes();

        PdfWordConversionResult conversion = LoadSemanticPdf(pdf).ConvertToWordWithEvidence(new PdfWordExportOptions());
        using OfficeWordDocument importedDocument = conversion.Value;

        Assert.Contains(conversion.Report.Warnings, warning =>
            warning.Code == "pdf-vector-graphics-reconstructed-semantically" &&
            warning.Severity == OfficeDiagnosticSeverity.Information &&
            warning.Details.TryGetValue("UnrepresentedVectorPrimitiveCount", out string? count) &&
            count == "0");
    }

    [Fact]
    public void PdfSemanticImport_RotatedPureTableBordersAreRepresentedSemantics() {
        byte[] source = PdfCore.PdfDocument.Create(new PdfCore.PdfCreateOptions { BackgroundColor = null })
            .Table(new[] {
                new[] { "Code", "Value" },
                new[] { "A", "1" },
                new[] { "B", "2" }
            }, style: new PdfCore.PdfTableStyle {
                HeaderRowCount = 1,
                HeaderFill = null,
                BandedRowFill = null,
                FooterFill = null,
                ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(60D), global::OfficeIMO.OfficeLength.Points(60D) }
            })
            .ToBytes();
        byte[] rotated = PdfCore.PdfPageEditor.RotatePages(source, 90, 1);

        PdfCore.PdfDocumentReadResult logical = LoadSemanticPdf(rotated);
        Assert.Single(logical.Pages[0].Tables);
        PdfWordConversionResult conversion = logical.ConvertToWordWithEvidence(new PdfWordExportOptions());
        using OfficeWordDocument importedDocument = conversion.Value;

        PdfCore.PdfConversionWarning warning = Assert.Single(conversion.Report.Warnings, warning =>
            warning.Code == "pdf-vector-graphics-reconstructed-semantically");
        Assert.Equal("0", warning.Details["UnrepresentedVectorPrimitiveCount"]);
        Assert.Equal(OfficeDiagnosticSeverity.Information, warning.Severity);
    }

    [Fact]
    public void PdfSemanticImport_VectorArtworkInsideDetectedTableIsReportedAsLoss() {
        var shape = OfficeShape.Rectangle(18D, 10D);
        shape.FillColor = OfficeColor.Blue;
        byte[] pdf = PdfCore.PdfDocument.Create(new PdfCore.PdfCreateOptions {
                PageSetup = { Size = new global::OfficeIMO.OfficePageSize(global::OfficeIMO.OfficeLength.Points(240), global::OfficeIMO.OfficeLength.Points(180)) }
            })
            .Table(new[] {
                new[] { "Code", "Value" },
                new[] { "A", "1" },
                new[] { "B", "2" }
            }, style: new PdfCore.PdfTableStyle {
                HeaderRowCount = 1,
                HeaderFill = null,
                BandedRowFill = null,
                FooterFill = null,
                ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(60D), global::OfficeIMO.OfficeLength.Points(60D) }
            })
            .Canvas(canvas => canvas.Shape(shape, global::OfficeIMO.OfficeLength.Points(80D), global::OfficeIMO.OfficeLength.Points(115D)))
            .ToBytes();

        PdfWordConversionResult conversion = LoadSemanticPdf(pdf).ConvertToWordWithEvidence(new PdfWordExportOptions());
        using OfficeWordDocument importedDocument = conversion.Value;

        Assert.Contains(conversion.Report.Warnings, warning =>
            warning.Code == "pdf-vector-graphics-reconstructed-semantically" &&
            warning.Severity == OfficeDiagnosticSeverity.Warning &&
            warning.Details.TryGetValue("UnrepresentedVectorPrimitiveCount", out string? count) &&
            int.Parse(count, System.Globalization.CultureInfo.InvariantCulture) > 0);
        Assert.True(conversion.HasLoss);
    }

    [Fact]
    public void PdfSemanticImport_HorizontalArtworkInsideTableCellIsNotTreatedAsABorder() {
        OfficeShape line = OfficeShape.Line(0D, 0D, 55D, 0D);
        line.StrokeColor = OfficeColor.Blue;
        line.StrokeWidth = 1D;
        byte[] pdf = PdfCore.PdfDocument.Create(new PdfCore.PdfCreateOptions {
                PageSetup = { Size = new global::OfficeIMO.OfficePageSize(global::OfficeIMO.OfficeLength.Points(240), global::OfficeIMO.OfficeLength.Points(180)) }
            })
            .Table(new[] {
                new[] { "Code", "Value" },
                new[] { "A", "1" },
                new[] { "B", "2" }
            }, style: new PdfCore.PdfTableStyle {
                HeaderRowCount = 1,
                HeaderFill = null,
                BandedRowFill = null,
                FooterFill = null,
                ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(60D), global::OfficeIMO.OfficeLength.Points(60D) }
            })
            .Canvas(canvas => canvas.Shape(line, global::OfficeIMO.OfficeLength.Points(50D), global::OfficeIMO.OfficeLength.Points(115D)))
            .ToBytes();

        PdfWordConversionResult conversion = LoadSemanticPdf(pdf).ConvertToWordWithEvidence(new PdfWordExportOptions());
        using OfficeWordDocument importedDocument = conversion.Value;

        Assert.Contains(conversion.Report.Warnings, warning =>
            warning.Code == "pdf-vector-graphics-reconstructed-semantically" &&
            warning.Severity == OfficeDiagnosticSeverity.Warning &&
            warning.Details.TryGetValue("UnrepresentedVectorPrimitiveCount", out string? count) &&
            int.Parse(count, System.Globalization.CultureInfo.InvariantCulture) > 0);
        Assert.True(conversion.HasLoss);
        Assert.ThrowsAny<OfficeConversionException>(() => conversion.Report.ThrowIfLoss());
    }

    [Fact]
    public void PdfSemanticImport_PageRanges_ImportsOnlySelectedPages() {
        byte[] pdf = PdfCore.PdfDocument.Create(new PdfCore.PdfCreateOptions {
                PageSetup = {
                    Size = new global::OfficeIMO.OfficePageSize(global::OfficeIMO.OfficeLength.Points(320), global::OfficeIMO.OfficeLength.Points(220)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(36), Right = global::OfficeIMO.OfficeLength.Points(36), Top = global::OfficeIMO.OfficeLength.Points(36), Bottom = global::OfficeIMO.OfficeLength.Points(36) }
                }
            })
            .H1("First Page Marker")
            .PageBreak()
            .H1("Second Page Marker")
            .Paragraph(paragraph => paragraph.AddText("Only selected page body."))
            .ToBytes();
        var options = new PdfWordExportOptions();
        PdfCore.PdfDocumentReadResult logical = PdfCore.PdfDocumentReadResult.LoadPageRanges(
            pdf,
            CreateSemanticLayoutOptions(),
            new[] { PdfCore.PdfPageRange.From(2, 2) });

        PdfWordConversionResult conversion = logical.ConvertToWordWithEvidence(options);
        using OfficeWordDocument importedDocument = conversion.Value;
        byte[] documentBytes = importedDocument.ToBytes();

        using WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(documentBytes), false);
        Assert.Empty(new OpenXmlValidator().Validate(package).ToList());
        string text = string.Concat(GetPdfSemanticBody(package).Descendants<Text>().Select(item => item.Text));
        Assert.DoesNotContain("First Page Marker", text, StringComparison.Ordinal);
        Assert.Contains("Second Page Marker", text, StringComparison.Ordinal);
        Assert.Contains("Only selected page body.", text, StringComparison.Ordinal);
    }

    [Fact]
    public void PdfSemanticImport_LoadedDocumentPageRanges_ImportsOnlySelectedPages() {
        byte[] pdf = PdfCore.PdfDocument.Create(new PdfCore.PdfCreateOptions {
                PageSetup = {
                    Size = new global::OfficeIMO.OfficePageSize(global::OfficeIMO.OfficeLength.Points(320), global::OfficeIMO.OfficeLength.Points(220)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(36), Right = global::OfficeIMO.OfficeLength.Points(36), Top = global::OfficeIMO.OfficeLength.Points(36), Bottom = global::OfficeIMO.OfficeLength.Points(36) }
                }
            })
            .H1("Loaded First Page Marker")
            .PageBreak()
            .H1("Loaded Second Page Marker")
            .Paragraph(paragraph => paragraph.AddText("Loaded selected page body."))
            .ToBytes();
        PdfCore.PdfReadDocument readDocument = PdfCore.PdfReadDocument.Open(pdf);
        PdfCore.PdfDocumentReadResult logical = PdfCore.PdfDocumentReadResult.FromPageRanges(
            readDocument,
            CreateSemanticLayoutOptions(),
            new[] { PdfCore.PdfPageRange.From(2, 2) });
        using OfficeWordDocument document = (logical.ConvertToWordWithEvidence()).Value;

        Body body = WordPartXml.Body(document);
        string text = string.Concat(body.Descendants<Text>().Select(item => item.Text));
        Assert.DoesNotContain("Loaded First Page Marker", text, StringComparison.Ordinal);
        Assert.Contains("Loaded Second Page", text, StringComparison.Ordinal);
        Assert.Contains("Loaded selected page body.", text, StringComparison.Ordinal);
    }

    [Fact]
    public void PdfSemanticImport_UnsafeUriLinks_AreDiagnosticsNotActiveRelationships() {
        byte[] pdf = PdfCore.PdfDocument.Create(new PdfCore.PdfCreateOptions {
                PageSetup = {
                    Size = new global::OfficeIMO.OfficePageSize(global::OfficeIMO.OfficeLength.Points(320), global::OfficeIMO.OfficeLength.Points(220)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(36), Right = global::OfficeIMO.OfficeLength.Points(36), Top = global::OfficeIMO.OfficeLength.Points(36), Bottom = global::OfficeIMO.OfficeLength.Points(36) }
                }
            })
            .H1("Unsafe Link", linkUri: "javascript:alert(1)", linkContents: "Unsafe Link")
            .Paragraph(paragraph => paragraph.AddText("The unsafe PDF action remains inert in Word."))
            .ToBytes();
        var options = new PdfWordExportOptions();

        PdfWordConversionResult conversion = LoadSemanticPdf(pdf).ConvertToWordWithEvidence(options);
        using OfficeWordDocument importedDocument = conversion.Value;
        byte[] documentBytes = importedDocument.ToBytes();

        Assert.Contains(conversion.Report.Warnings, warning => warning.Code == "pdf-uri-link-skipped-unsafe");
        Assert.DoesNotContain(conversion.Report.Warnings, warning => warning.Code == "pdf-uri-link-reconstructed");

        using WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(documentBytes), false);
        Assert.Empty(new OpenXmlValidator().Validate(package).ToList());
        Assert.Empty(package.MainDocumentPart!.HyperlinkRelationships);
        Assert.Empty(GetPdfSemanticBody(package).Descendants<Hyperlink>());
    }

    [Fact]
    public void PdfSemanticImport_DisabledUriLinks_DoNotCreateActiveWordHyperlinks() {
        byte[] pdf = PdfCore.PdfDocument.Create(new PdfCore.PdfCreateOptions {
                PageSetup = {
                    Size = new global::OfficeIMO.OfficePageSize(global::OfficeIMO.OfficeLength.Points(320), global::OfficeIMO.OfficeLength.Points(220)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(36), Right = global::OfficeIMO.OfficeLength.Points(36), Top = global::OfficeIMO.OfficeLength.Points(36), Bottom = global::OfficeIMO.OfficeLength.Points(36) }
                }
            })
            .H1("Disabled URI Link", linkUri: "https://example.com/disabled", linkContents: "Disabled URI Link")
            .ToBytes();
        var options = new PdfWordExportOptions {
            ImportUriLinks = false,
            ImportInternalLinks = true,

        };

        PdfWordConversionResult conversion = LoadSemanticPdf(pdf).ConvertToWordWithEvidence(options);
        using OfficeWordDocument importedDocument = conversion.Value;
        byte[] documentBytes = importedDocument.ToBytes();

        Assert.DoesNotContain(conversion.Report.Warnings, warning => warning.Code == "pdf-uri-link-reconstructed");
        using WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(documentBytes), false);
        Assert.Empty(new OpenXmlValidator().Validate(package).ToList());
        Assert.Empty(package.MainDocumentPart!.HyperlinkRelationships);
        Assert.Empty(GetPdfSemanticBody(package).Descendants<Hyperlink>());
        Assert.Contains(GetPdfSemanticBody(package).Descendants<Text>(), text => text.Text == "Disabled URI Link");
    }

    [Fact]
    public void PdfSemanticImport_InternalLinks_BecomeWordBookmarkHyperlinks() {
        byte[] pdf = PdfCore.PdfDocument.Create(new PdfCore.PdfCreateOptions {
                PageSetup = {
                    Size = new global::OfficeIMO.OfficePageSize(global::OfficeIMO.OfficeLength.Points(360), global::OfficeIMO.OfficeLength.Points(240)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(36), Right = global::OfficeIMO.OfficeLength.Points(36), Top = global::OfficeIMO.OfficeLength.Points(36), Bottom = global::OfficeIMO.OfficeLength.Points(36) }
                },
                CreateOutlineFromHeadings = true
            })
            .H1("Jump to details", linkDestinationName: "Details", linkContents: "Heading jump metadata")
            .Paragraph(paragraph => paragraph.AddText("Introductory text before the destination."))
            .Bookmark("Details")
            .H2("Details")
            .Paragraph(paragraph => paragraph.AddText("Destination content survives as editable Word text."))
            .ToBytes();
        var options = new PdfWordExportOptions();

        PdfWordConversionResult conversion = LoadSemanticPdf(pdf).ConvertToWordWithEvidence(options);
        using OfficeWordDocument importedDocument = conversion.Value;
        byte[] documentBytes = importedDocument.ToBytes();

        Assert.Contains(conversion.Report.Warnings, warning => warning.Code == "pdf-internal-link-reconstructed");
        Assert.DoesNotContain(conversion.Report.Warnings, warning => warning.Code == "pdf-link-annotation-not-reconstructed");
        using WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(documentBytes), false);
        Assert.Empty(new OpenXmlValidator().Validate(package).ToList());
        Assert.Empty(package.MainDocumentPart!.HyperlinkRelationships);

        Body body = GetPdfSemanticBody(package);
        Hyperlink hyperlink = Assert.Single(body.Descendants<Hyperlink>(), link => ReadHyperlinkText(link) == "Jump to details");
        string anchor = Assert.IsType<string>(hyperlink.Anchor?.Value);
        Assert.StartsWith("OfficeIMO_Pdf_Dest_Details", anchor, StringComparison.Ordinal);
        Assert.Contains(body.Descendants<BookmarkStart>(), bookmark => bookmark.Name?.Value == anchor);
        Assert.Contains(body.Descendants<Text>(), text => text.Text == "Details");
    }

    [Fact]
    public void PdfSemanticImport_ReconstructedLinkReportsSupplementalActionsAsLoss() {
        PdfCore.PdfDocumentReadResult logical = LoadSemanticPdf(BuildLinkWithSupplementalActionsPdf());
        PdfCore.PdfAnnotation annotation = Assert.Single(
            Assert.Single(logical.Pages).Annotations,
            static item => string.Equals(item.Subtype, "Link", StringComparison.OrdinalIgnoreCase));
        int expectedActionCount = annotation.AdditionalActions.Count + annotation.ChainedActions.Count;
        Assert.Equal(2, expectedActionCount);

        PdfWordConversionResult conversion = logical.ConvertToWordWithEvidence(new PdfWordExportOptions());
        using OfficeWordDocument importedDocument = conversion.Value;

        Assert.Contains(conversion.Report.Warnings, static warning => warning.Code == "pdf-uri-link-reconstructed");
        PdfCore.PdfConversionWarning warning = Assert.Single(
            conversion.Report.Warnings,
            static item => item.Code == "pdf-link-actions-not-reconstructed");
        Assert.Equal(OfficeConversionLossKind.Omission, warning.LossKind);
        Assert.Equal(expectedActionCount.ToString(System.Globalization.CultureInfo.InvariantCulture), warning.Details["ActionCount"]);
        Assert.True(conversion.HasLoss);
        Assert.ThrowsAny<OfficeConversionException>(() => conversion.ThrowIfLoss());
    }

    [Fact]
    public void PdfSemanticImport_DisabledImageImport_UsesEditablePlaceholder() {
        byte[] pdf = PdfCore.PdfDocument.Create(new PdfCore.PdfCreateOptions {
                PageSetup = {
                    Size = new global::OfficeIMO.OfficePageSize(global::OfficeIMO.OfficeLength.Points(320), global::OfficeIMO.OfficeLength.Points(220)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(36), Right = global::OfficeIMO.OfficeLength.Points(36), Top = global::OfficeIMO.OfficeLength.Points(36), Bottom = global::OfficeIMO.OfficeLength.Points(36) }
                }
            })
            .H1("Image Placeholder Policy")
            .Image(PdfPngTestImages.CreateRgbPng(1, 1), 24, 24, altText: "Placeholder policy pixel")
            .ToBytes();
        var options = new PdfWordExportOptions {
            ImageImport = PdfWordImageImport.Placeholders
        };

        PdfWordConversionResult conversion = LoadSemanticPdf(pdf).ConvertToWordWithEvidence(options);
        using OfficeWordDocument importedDocument = conversion.Value;
        byte[] documentBytes = importedDocument.ToBytes();

        Assert.DoesNotContain(conversion.Report.Warnings, warning => warning.Code == "pdf-image-embedded");
        Assert.Contains(conversion.Report.Warnings, warning =>
            warning.Code == "pdf-image-placeholder" &&
            warning.LossKind == OfficeConversionLossKind.Omission);
        Assert.True(conversion.Report.HasLoss);
        using WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(documentBytes), false);
        Assert.Empty(new OpenXmlValidator().Validate(package).ToList());
        Assert.Empty(package.MainDocumentPart!.ImageParts);
        Assert.Contains(GetPdfSemanticBody(package).Descendants<Text>(), text => text.Text.Contains("[PDF image: page 1", StringComparison.Ordinal));
        Assert.Contains(GetPdfSemanticBody(package).Descendants<Text>(), text => text.Text.Contains("image-import-disabled", StringComparison.Ordinal));
    }

    [Fact]
    public void PdfSemanticImport_RawDeviceRgbImageStreams_AreEmbeddedAsNativeWordImages() {
        byte[] pdf = BuildRawDeviceRgbImagePdf();
        var options = new PdfWordExportOptions();

        PdfWordConversionResult conversion = LoadSemanticPdf(pdf).ConvertToWordWithEvidence(options);
        using OfficeWordDocument importedDocument = conversion.Value;
        byte[] documentBytes = importedDocument.ToBytes();

        Assert.Contains(conversion.Report.Warnings, warning => warning.Code == "pdf-image-embedded");
        Assert.DoesNotContain(conversion.Report.Warnings, warning => warning.Code == "pdf-image-placeholder");
        Assert.DoesNotContain(conversion.Report.Warnings, warning => warning.Code == "pdf-image-embedding-skipped");
        using WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(documentBytes), false);
        Assert.Empty(new OpenXmlValidator().Validate(package).ToList());
        Assert.Single(package.MainDocumentPart!.ImageParts);
        Assert.NotEmpty(GetPdfSemanticBody(package).Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>());
        Assert.DoesNotContain(GetPdfSemanticBody(package).Descendants<Text>(), text => text.Text.Contains("[PDF image: page 1", StringComparison.Ordinal));
    }

    [Fact]
    public void PdfSemanticImport_FilterChainDeviceRgbImageStreams_AreEmbeddedAsNativeWordImages() {
        byte[] pdf = BuildAsciiHexFlateDeviceRgbImagePdf();
        var options = new PdfWordExportOptions();

        PdfWordConversionResult conversion = LoadSemanticPdf(pdf).ConvertToWordWithEvidence(options);
        using OfficeWordDocument importedDocument = conversion.Value;
        byte[] documentBytes = importedDocument.ToBytes();

        Assert.Contains(conversion.Report.Warnings, warning => warning.Code == "pdf-image-embedded");
        Assert.DoesNotContain(conversion.Report.Warnings, warning => warning.Code == "pdf-image-placeholder");
        Assert.DoesNotContain(conversion.Report.Warnings, warning => warning.Code == "pdf-image-embedding-skipped");
        using WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(documentBytes), false);
        Assert.Empty(new OpenXmlValidator().Validate(package).ToList());
        Assert.Single(package.MainDocumentPart!.ImageParts);
        Assert.NotEmpty(GetPdfSemanticBody(package).Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>());
        Assert.DoesNotContain(GetPdfSemanticBody(package).Descendants<Text>(), text => text.Text.Contains("[PDF image: page 1", StringComparison.Ordinal));
    }

    [Fact]
    public void PdfSemanticImport_DctImageStreamsWithUnresolvedSoftMask_AreNotEmbedded() {
        byte[] pdf = BuildDeviceRgbJpegSoftMaskImagePdf();
        var options = new PdfWordExportOptions();

        PdfWordConversionResult conversion = LoadSemanticPdf(pdf).ConvertToWordWithEvidence(options);
        using OfficeWordDocument importedDocument = conversion.Value;
        byte[] documentBytes = importedDocument.ToBytes();

        Assert.DoesNotContain(conversion.Report.Warnings, warning => warning.Code == "pdf-image-embedded");
        Assert.Contains(conversion.Report.Warnings, warning =>
            warning.Code == "pdf-image-transparency-mask-not-resolved" &&
            warning.LossKind == OfficeConversionLossKind.Omission &&
            warning.Details.TryGetValue("MaskKind", out string? maskKind) &&
            maskKind == "soft-mask");
        Assert.ThrowsAny<OfficeConversionException>(() => conversion.ThrowIfLoss());
        Assert.DoesNotContain(conversion.Report.Warnings, warning => warning.Code == "pdf-image-placeholder");
        Assert.DoesNotContain(conversion.Report.Warnings, warning => warning.Code == "pdf-image-embedding-skipped");
        using WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(documentBytes), false);
        Assert.Empty(new OpenXmlValidator().Validate(package).ToList());
        Assert.Empty(package.MainDocumentPart!.ImageParts);
        Assert.Empty(GetPdfSemanticBody(package).Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>());
        Assert.DoesNotContain(GetPdfSemanticBody(package).Descendants<Text>(), text => text.Text.Contains("[PDF image:", StringComparison.Ordinal));
    }

    [Fact]
    public void PdfSemanticImport_ColorKeyMaskedImageStreams_AreEmbeddedAsNativeWordImages() {
        byte[] pdf = BuildDeviceRgbColorKeyMaskImagePdf();
        var options = new PdfWordExportOptions();

        PdfWordConversionResult conversion = LoadSemanticPdf(pdf).ConvertToWordWithEvidence(options);
        using OfficeWordDocument importedDocument = conversion.Value;
        byte[] documentBytes = importedDocument.ToBytes();

        Assert.Contains(conversion.Report.Warnings, warning => warning.Code == "pdf-image-embedded");
        Assert.DoesNotContain(conversion.Report.Warnings, warning => warning.Code == "pdf-image-placeholder");
        Assert.DoesNotContain(conversion.Report.Warnings, warning => warning.Code == "pdf-image-embedding-skipped");
        using WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(documentBytes), false);
        Assert.Empty(new OpenXmlValidator().Validate(package).ToList());
        Assert.Single(package.MainDocumentPart!.ImageParts);
        Assert.NotEmpty(GetPdfSemanticBody(package).Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>());
        Assert.DoesNotContain(GetPdfSemanticBody(package).Descendants<Text>(), text => text.Text.Contains("[PDF image: page 1", StringComparison.Ordinal));
    }

    [Fact]
    public void PdfSemanticImport_DeviceCmykImageStreams_AreEmbeddedAsNativeWordImages() {
        byte[] pdf = BuildRawDeviceCmykImagePdf();
        var options = new PdfWordExportOptions();

        PdfWordConversionResult conversion = LoadSemanticPdf(pdf).ConvertToWordWithEvidence(options);
        using OfficeWordDocument importedDocument = conversion.Value;
        byte[] documentBytes = importedDocument.ToBytes();

        Assert.Contains(conversion.Report.Warnings, warning => warning.Code == "pdf-image-embedded");
        Assert.DoesNotContain(conversion.Report.Warnings, warning => warning.Code == "pdf-image-placeholder");
        Assert.DoesNotContain(conversion.Report.Warnings, warning => warning.Code == "pdf-image-embedding-skipped");
        using WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(documentBytes), false);
        Assert.Empty(new OpenXmlValidator().Validate(package).ToList());
        Assert.Single(package.MainDocumentPart!.ImageParts);
        Assert.NotEmpty(GetPdfSemanticBody(package).Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>());
        Assert.DoesNotContain(GetPdfSemanticBody(package).Descendants<Text>(), text => text.Text.Contains("[PDF image: page 1", StringComparison.Ordinal));
    }

    [Fact]
    public void PdfSemanticImport_DeviceCmykSoftMaskImageStreams_AreEmbeddedAsNativeWordImages() {
        byte[] pdf = BuildDeviceCmykSoftMaskImagePdf();
        var options = new PdfWordExportOptions();

        PdfWordConversionResult conversion = LoadSemanticPdf(pdf).ConvertToWordWithEvidence(options);
        using OfficeWordDocument importedDocument = conversion.Value;
        byte[] documentBytes = importedDocument.ToBytes();

        Assert.Contains(conversion.Report.Warnings, warning => warning.Code == "pdf-image-embedded");
        Assert.DoesNotContain(conversion.Report.Warnings, warning => warning.Code == "pdf-image-placeholder");
        Assert.DoesNotContain(conversion.Report.Warnings, warning => warning.Code == "pdf-image-embedding-skipped");
        using WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(documentBytes), false);
        Assert.Empty(new OpenXmlValidator().Validate(package).ToList());
        Assert.Single(package.MainDocumentPart!.ImageParts);
        Assert.NotEmpty(GetPdfSemanticBody(package).Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>());
        Assert.DoesNotContain(GetPdfSemanticBody(package).Descendants<Text>(), text => text.Text.Contains("[PDF image: page 1", StringComparison.Ordinal));
    }

    [Fact]
    public void PdfSemanticImport_IndexedImageStreams_AreEmbeddedAsNativeWordImages() {
        byte[] pdf = BuildRawIndexedRgbImagePdf();
        var options = new PdfWordExportOptions();

        PdfWordConversionResult conversion = LoadSemanticPdf(pdf).ConvertToWordWithEvidence(options);
        using OfficeWordDocument importedDocument = conversion.Value;
        byte[] documentBytes = importedDocument.ToBytes();

        Assert.Contains(conversion.Report.Warnings, warning => warning.Code == "pdf-image-embedded");
        Assert.DoesNotContain(conversion.Report.Warnings, warning => warning.Code == "pdf-image-placeholder");
        Assert.DoesNotContain(conversion.Report.Warnings, warning => warning.Code == "pdf-image-embedding-skipped");
        using WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(documentBytes), false);
        Assert.Empty(new OpenXmlValidator().Validate(package).ToList());
        Assert.Single(package.MainDocumentPart!.ImageParts);
        Assert.NotEmpty(GetPdfSemanticBody(package).Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>());
        Assert.DoesNotContain(GetPdfSemanticBody(package).Descendants<Text>(), text => text.Text.Contains("[PDF image: page 1", StringComparison.Ordinal));
    }

    [Fact]
    public void PdfSemanticImport_IndexedSoftMaskImageStreams_AreEmbeddedAsNativeWordImages() {
        byte[] pdf = BuildIndexedSoftMaskImagePdf();
        var options = new PdfWordExportOptions();

        PdfWordConversionResult conversion = LoadSemanticPdf(pdf).ConvertToWordWithEvidence(options);
        using OfficeWordDocument importedDocument = conversion.Value;
        byte[] documentBytes = importedDocument.ToBytes();

        Assert.Contains(conversion.Report.Warnings, warning => warning.Code == "pdf-image-embedded");
        Assert.DoesNotContain(conversion.Report.Warnings, warning => warning.Code == "pdf-image-placeholder");
        Assert.DoesNotContain(conversion.Report.Warnings, warning => warning.Code == "pdf-image-embedding-skipped");
        using WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(documentBytes), false);
        Assert.Empty(new OpenXmlValidator().Validate(package).ToList());
        Assert.Single(package.MainDocumentPart!.ImageParts);
        Assert.NotEmpty(GetPdfSemanticBody(package).Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>());
        Assert.DoesNotContain(GetPdfSemanticBody(package).Descendants<Text>(), text => text.Text.Contains("[PDF image: page 1", StringComparison.Ordinal));
    }

    [Fact]
    public void PdfSemanticImport_IndexedColorKeyMaskedImageStreams_AreEmbeddedAsNativeWordImages() {
        byte[] pdf = BuildIndexedColorKeyMaskImagePdf();
        var options = new PdfWordExportOptions();

        PdfWordConversionResult conversion = LoadSemanticPdf(pdf).ConvertToWordWithEvidence(options);
        using OfficeWordDocument importedDocument = conversion.Value;
        byte[] documentBytes = importedDocument.ToBytes();

        Assert.Contains(conversion.Report.Warnings, warning => warning.Code == "pdf-image-embedded");
        Assert.DoesNotContain(conversion.Report.Warnings, warning => warning.Code == "pdf-image-placeholder");
        Assert.DoesNotContain(conversion.Report.Warnings, warning => warning.Code == "pdf-image-embedding-skipped");
        using WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(documentBytes), false);
        Assert.Empty(new OpenXmlValidator().Validate(package).ToList());
        Assert.Single(package.MainDocumentPart!.ImageParts);
        Assert.NotEmpty(GetPdfSemanticBody(package).Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>());
        Assert.DoesNotContain(GetPdfSemanticBody(package).Descendants<Text>(), text => text.Text.Contains("[PDF image: page 1", StringComparison.Ordinal));
    }

    [Fact]
    public void PdfSemanticImport_ImageMaskStreams_AreEmbeddedAsNativeWordImages() {
        byte[] pdf = BuildImageMaskPdf();
        var options = new PdfWordExportOptions();

        PdfWordConversionResult conversion = LoadSemanticPdf(pdf).ConvertToWordWithEvidence(options);
        using OfficeWordDocument importedDocument = conversion.Value;
        byte[] documentBytes = importedDocument.ToBytes();

        Assert.Contains(conversion.Report.Warnings, warning => warning.Code == "pdf-image-embedded");
        Assert.DoesNotContain(conversion.Report.Warnings, warning => warning.Code == "pdf-image-placeholder");
        Assert.DoesNotContain(conversion.Report.Warnings, warning => warning.Code == "pdf-image-embedding-skipped");
        using WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(documentBytes), false);
        Assert.Empty(new OpenXmlValidator().Validate(package).ToList());
        Assert.Single(package.MainDocumentPart!.ImageParts);
        Assert.NotEmpty(GetPdfSemanticBody(package).Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>());
        Assert.DoesNotContain(GetPdfSemanticBody(package).Descendants<Text>(), text => text.Text.Contains("[PDF image: page 1", StringComparison.Ordinal));
    }

    [Fact]
    public void PdfSemanticImport_DecodeRemappedImageStreams_AreEmbeddedAsNativeWordImages() {
        byte[] pdf = BuildRawDeviceGrayInvertedDecodeImagePdf();
        var options = new PdfWordExportOptions();

        PdfWordConversionResult conversion = LoadSemanticPdf(pdf).ConvertToWordWithEvidence(options);
        using OfficeWordDocument importedDocument = conversion.Value;
        byte[] documentBytes = importedDocument.ToBytes();

        Assert.Contains(conversion.Report.Warnings, warning => warning.Code == "pdf-image-embedded");
        Assert.DoesNotContain(conversion.Report.Warnings, warning => warning.Code == "pdf-image-placeholder");
        Assert.DoesNotContain(conversion.Report.Warnings, warning => warning.Code == "pdf-image-embedding-skipped");
        using WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(documentBytes), false);
        Assert.Empty(new OpenXmlValidator().Validate(package).ToList());
        Assert.Single(package.MainDocumentPart!.ImageParts);
        Assert.NotEmpty(GetPdfSemanticBody(package).Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>());
        Assert.DoesNotContain(GetPdfSemanticBody(package).Descendants<Text>(), text => text.Text.Contains("[PDF image: page 1", StringComparison.Ordinal));
    }

    [Fact]
    public void PdfSemanticImport_IccBasedImageStreams_AreEmbeddedAsNativeWordImages() {
        byte[] pdf = BuildRawIccBasedRgbImagePdf();
        var options = new PdfWordExportOptions();

        PdfWordConversionResult conversion = LoadSemanticPdf(pdf).ConvertToWordWithEvidence(options);
        using OfficeWordDocument importedDocument = conversion.Value;
        byte[] documentBytes = importedDocument.ToBytes();

        Assert.Contains(conversion.Report.Warnings, warning => warning.Code == "pdf-image-embedded");
        Assert.DoesNotContain(conversion.Report.Warnings, warning => warning.Code == "pdf-image-placeholder");
        Assert.DoesNotContain(conversion.Report.Warnings, warning => warning.Code == "pdf-image-embedding-skipped");
        using WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(documentBytes), false);
        Assert.Empty(new OpenXmlValidator().Validate(package).ToList());
        Assert.Single(package.MainDocumentPart!.ImageParts);
        Assert.NotEmpty(GetPdfSemanticBody(package).Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>());
        Assert.DoesNotContain(GetPdfSemanticBody(package).Descendants<Text>(), text => text.Text.Contains("[PDF image: page 1", StringComparison.Ordinal));
    }

    private static PdfCore.PdfDocumentReadResult LoadSemanticPdf(byte[] pdf) =>
        PdfCore.PdfDocumentReadResult.Load(pdf, CreateSemanticLayoutOptions());

    private static PdfCore.PdfTextLayoutOptions CreateSemanticLayoutOptions() => new PdfCore.PdfTextLayoutOptions {
        ForceSingleColumn = true
    };

    private static Body GetPdfSemanticBody(WordprocessingDocument package) {
        return package.MainDocumentPart?.Document?.Body
            ?? throw new InvalidOperationException("The saved document body is missing.");
    }

    private static string ReadParagraphText(Paragraph paragraph) {
        return string.Concat(paragraph.Descendants<Text>().Select(text => text.Text ?? string.Empty));
    }

    private static string ReadHyperlinkText(Hyperlink hyperlink) {
        return string.Concat(hyperlink.Descendants<Text>().Select(text => text.Text ?? string.Empty));
    }

    private static string[] ReadPdfSemanticRowText(TableRow row) {
        return row.Elements<TableCell>()
            .Select(cell => string.Concat(cell.Descendants<Text>().Select(text => text.Text ?? string.Empty)))
            .ToArray();
    }

    private static JustificationValues? ReadPdfSemanticCellAlignment(TableRow row, int columnIndex) {
        return row.Elements<TableCell>()
            .ElementAt(columnIndex)
            .Elements<Paragraph>()
            .FirstOrDefault()?
            .ParagraphProperties?
            .Justification?
            .Val?
            .Value;
    }

    [Fact]
    public void PdfSemanticImportBoundsImageTextOverlapComparisons() {
        byte[] pdf = PdfCore.PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddText("First visible line"))
            .Paragraph(paragraph => paragraph.AddText("Second visible line"))
            .Image(PdfPngTestImages.CreateRgbPng(1, 1), 24, 24)
            .ToBytes();
        var options = new PdfWordExportOptions { MaxImageTextOverlapComparisons = 1 };

        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => LoadSemanticPdf(pdf).ConvertToWordWithEvidence(options));
    }

    [Fact]
    public void PdfSemanticImportSharesImageTextOverlapBudgetAcrossPages() {
        byte[] image = PdfPngTestImages.CreateRgbPng(1, 1);
        byte[] pdf = PdfCore.PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddText("First page text"))
            .Image(image, 24, 24)
            .PageBreak()
            .Paragraph(paragraph => paragraph.AddText("Second page text"))
            .Image(image, 24, 24)
            .ToBytes();
        var options = new PdfWordExportOptions { MaxImageTextOverlapComparisons = 1 };

        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => LoadSemanticPdf(pdf).ConvertToWordWithEvidence(options));
    }

    private static byte[] BuildRawDeviceRgbImagePdf() {
        return BuildDeviceRgbImagePdf("abc", string.Empty);
    }

    private static byte[] BuildLinkWithSupplementalActionsPdf() {
        string pdf = string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj",
            "<< /Type /Catalog /Pages 2 0 R >>",
            "endobj",
            "2 0 obj",
            "<< /Type /Pages /Count 1 /Kids [3 0 R] >>",
            "endobj",
            "3 0 obj",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 320 220] /Contents 4 0 R /Annots [5 0 R] >>",
            "endobj",
            "4 0 obj",
            "<< /Length 0 >> stream",
            "",
            "endstream endobj",
            "5 0 obj",
            "<< /Type /Annot /Subtype /Link /Rect [40 160 180 182] /Contents (Preserved link) /A << /S /URI /URI (https://example.com/preserved) /Next 6 0 R >> /AA << /E 7 0 R >> >>",
            "endobj",
            "6 0 obj",
            "<< /S /JavaScript /JS (app.alert('chained')) >>",
            "endobj",
            "7 0 obj",
            "<< /S /Launch /F (tool.exe) >>",
            "endobj",
            "trailer",
            "<< /Root 1 0 R /Size 8 >>",
            "%%EOF"
        }) + "\n";
        return System.Text.Encoding.ASCII.GetBytes(pdf);
    }

    private static byte[] BuildRawDeviceCmykImagePdf() {
        return BuildImagePdf("DeviceCMYK", "abc ", string.Empty);
    }

    private static byte[] BuildDeviceCmykSoftMaskImagePdf() {
        return BuildImagePdfWithColorSpace(
            "/DeviceCMYK",
            1,
            1,
            8,
            "abc ",
            " /SMask 6 0 R",
            new[] { BuildSoftMaskObject(6, 126) },
            7);
    }

    private static byte[] BuildDeviceRgbJpegSoftMaskImagePdf() {
        byte[] jpeg = CreateMinimalJpeg(2, 1);
        return BuildImagePdfWithColorSpace(
            "/DeviceRGB",
            2,
            1,
            8,
            PdfCore.PdfEncoding.Latin1GetString(jpeg),
            " /Filter /DCTDecode /SMask 6 0 R",
            new[] { BuildSoftMaskObject(6, new byte[] { 126, 64 }, 2, 1) },
            7);
    }

    private static byte[] BuildRawDeviceGrayInvertedDecodeImagePdf() {
        return BuildImagePdf("DeviceGray", "a", " /Decode [1 0]");
    }

    private static byte[] BuildRawIccBasedRgbImagePdf() {
        return BuildIccBasedImagePdf(3, "DeviceRGB", "abc");
    }

    private static byte[] BuildRawIndexedRgbImagePdf() {
        return BuildImagePdfWithColorSpace("[/Indexed /DeviceRGB 1 <FF000000FF00>]", 2, 1, 1, "@", string.Empty);
    }

    private static byte[] BuildIndexedSoftMaskImagePdf() {
        return BuildImagePdfWithColorSpace(
            "[/Indexed /DeviceRGB 1 <FF000000FF00>]",
            2,
            1,
            1,
            "@",
            " /SMask 6 0 R",
            new[] { BuildSoftMaskObject(6, new byte[] { 126, 64 }, 2, 1) },
            7);
    }

    private static byte[] BuildIndexedColorKeyMaskImagePdf() {
        return BuildImagePdfWithColorSpace(
            "[/Indexed /DeviceRGB 1 <FF000000FF00>]",
            2,
            1,
            1,
            "@",
            " /Mask [0 0]");
    }

    private static byte[] BuildImageMaskPdf() {
        string content = string.Join("\n", new[] {
            "q",
            "24 0 0 24 36 160 cm",
            "/Im1 Do",
            "Q"
        });

        string imageStreamData = "@";
        string pdf = string.Join("\n", new[] {
            "%PDF-1.4",
            "1 0 obj",
            "<< /Type /Catalog /Pages 2 0 R >>",
            "endobj",
            "2 0 obj",
            "<< /Type /Pages /Count 1 /Kids [3 0 R] >>",
            "endobj",
            "3 0 obj",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 220 220] /Resources << /XObject << /Im1 5 0 R >> >> /Contents 4 0 R >>",
            "endobj",
            "4 0 obj",
            "<< /Length " + Encoding.ASCII.GetByteCount(content).ToString(System.Globalization.CultureInfo.InvariantCulture) + " >>",
            "stream",
            content,
            "endstream",
            "endobj",
            "5 0 obj",
            "<< /Type /XObject /Subtype /Image /Width 2 /Height 1 /ImageMask true /Length " + Encoding.ASCII.GetByteCount(imageStreamData).ToString(System.Globalization.CultureInfo.InvariantCulture) + " >>",
            "stream",
            imageStreamData,
            "endstream",
            "endobj",
            "trailer",
            "<< /Root 1 0 R /Size 6 >>",
            "%%EOF"
        }) + "\n";

        return Encoding.ASCII.GetBytes(pdf);
    }

    private static byte[] BuildAsciiHexFlateDeviceRgbImagePdf() {
        string encoded = EncodeAsciiHex(BuildStoredZlib(new byte[] { 97, 98, 99 }));
        return BuildDeviceRgbImagePdf(encoded, " /Filter [/ASCIIHexDecode /FlateDecode]");
    }

    private static byte[] BuildDeviceRgbColorKeyMaskImagePdf() {
        return BuildImagePdfWithColorSpace("/DeviceRGB", 2, 1, 8, "ABCDEF", " /Mask [97 97 98 98 99 99]");
    }

    private static byte[] BuildDeviceRgbImagePdf(string imageStreamData, string imageDictionarySuffix) {
        return BuildImagePdf("DeviceRGB", imageStreamData, imageDictionarySuffix);
    }

    private static byte[] BuildImagePdf(string colorSpace, string imageStreamData, string imageDictionarySuffix) {
        return BuildImagePdfWithColorSpace("/" + colorSpace, 1, 1, 8, imageStreamData, imageDictionarySuffix);
    }

    private static byte[] BuildImagePdfWithColorSpace(
        string colorSpaceObject,
        int width,
        int height,
        int bitsPerComponent,
        string imageStreamData,
        string imageDictionarySuffix) {
        return BuildImagePdfWithColorSpace(colorSpaceObject, width, height, bitsPerComponent, imageStreamData, imageDictionarySuffix, Array.Empty<string>(), 6);
    }

    private static byte[] BuildIccBasedImagePdf(int componentCount, string alternateColorSpace, string imageStreamData) {
        string profileObject = string.Join("\n", new[] {
            "6 0 obj",
            "<< /N " + componentCount.ToString(System.Globalization.CultureInfo.InvariantCulture) + " /Alternate /" + alternateColorSpace + " /Length 0 >>",
            "stream",
            string.Empty,
            "endstream",
            "endobj"
        });
        return BuildImagePdfWithColorSpace("[/ICCBased 6 0 R]", 1, 1, 8, imageStreamData, string.Empty, new[] { profileObject }, 7);
    }

    private static string BuildSoftMaskObject(int objectNumber, byte alpha) {
        return BuildSoftMaskObject(objectNumber, new[] { alpha }, 1, 1);
    }

    private static string BuildSoftMaskObject(int objectNumber, byte[] alpha, int width, int height) {
        string encodedAlpha = EncodeAsciiHex(BuildStoredZlib(alpha));
        return string.Join("\n", new[] {
            objectNumber.ToString(System.Globalization.CultureInfo.InvariantCulture) + " 0 obj",
            "<< /Type /XObject /Subtype /Image /Width "
                + width.ToString(System.Globalization.CultureInfo.InvariantCulture)
                + " /Height "
                + height.ToString(System.Globalization.CultureInfo.InvariantCulture)
                + " /ColorSpace /DeviceGray /BitsPerComponent 8 /Filter [/ASCIIHexDecode /FlateDecode] /Length "
                + Encoding.ASCII.GetByteCount(encodedAlpha).ToString(System.Globalization.CultureInfo.InvariantCulture)
                + " >>",
            "stream",
            encodedAlpha,
            "endstream",
            "endobj"
        });
    }

    private static byte[] BuildImagePdfWithColorSpace(
        string colorSpaceObject,
        int width,
        int height,
        int bitsPerComponent,
        string imageStreamData,
        string imageDictionarySuffix,
        IReadOnlyList<string> additionalObjects,
        int trailerSize) {
        string content = string.Join("\n", new[] {
            "q",
            "24 0 0 24 36 160 cm",
            "/Im1 Do",
            "Q"
        });

        string pdf = string.Join("\n", new[] {
            "%PDF-1.4",
            "1 0 obj",
            "<< /Type /Catalog /Pages 2 0 R >>",
            "endobj",
            "2 0 obj",
            "<< /Type /Pages /Count 1 /Kids [3 0 R] >>",
            "endobj",
            "3 0 obj",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 220 220] /Resources << /XObject << /Im1 5 0 R >> >> /Contents 4 0 R >>",
            "endobj",
            "4 0 obj",
            "<< /Length " + Encoding.ASCII.GetByteCount(content).ToString(System.Globalization.CultureInfo.InvariantCulture) + " >>",
            "stream",
            content,
            "endstream",
            "endobj",
            "5 0 obj",
            "<< /Type /XObject /Subtype /Image /Width "
                + width.ToString(System.Globalization.CultureInfo.InvariantCulture)
                + " /Height "
                + height.ToString(System.Globalization.CultureInfo.InvariantCulture)
                + " /ColorSpace "
                + colorSpaceObject
                + " /BitsPerComponent "
                + bitsPerComponent.ToString(System.Globalization.CultureInfo.InvariantCulture)
                + " /Length "
                + imageStreamData.Length.ToString(System.Globalization.CultureInfo.InvariantCulture)
                + imageDictionarySuffix
                + " >>",
            "stream",
            imageStreamData,
            "endstream",
            "endobj",
            string.Join("\n", additionalObjects),
            "trailer",
            "<< /Root 1 0 R /Size " + trailerSize.ToString(System.Globalization.CultureInfo.InvariantCulture) + " >>",
            "%%EOF"
        }) + "\n";

        return PdfCore.PdfEncoding.Latin1GetBytes(pdf);
    }

    private static byte[] CreateMinimalJpeg(int width, int height) {
        return new byte[] {
            0xFF, 0xD8,
            0xFF, 0xC0,
            0x00, 0x11,
            0x08,
            (byte)(height >> 8), (byte)(height & 0xFF),
            (byte)(width >> 8), (byte)(width & 0xFF),
            0x03,
            0x01, 0x11, 0x00,
            0x02, 0x11, 0x00,
            0x03, 0x11, 0x00,
            0xFF, 0xD9
        };
    }

    private static byte[] BuildStoredZlib(byte[] data) {
        using var ms = new MemoryStream();
        ms.WriteByte(0x78);
        ms.WriteByte(0x01);
        ms.WriteByte(0x01);
        ms.WriteByte((byte)(data.Length & 0xFF));
        ms.WriteByte((byte)((data.Length >> 8) & 0xFF));
        int nlen = data.Length ^ 0xFFFF;
        ms.WriteByte((byte)(nlen & 0xFF));
        ms.WriteByte((byte)((nlen >> 8) & 0xFF));
        ms.Write(data, 0, data.Length);
        uint adler = Adler32(data);
        ms.WriteByte((byte)((adler >> 24) & 0xFF));
        ms.WriteByte((byte)((adler >> 16) & 0xFF));
        ms.WriteByte((byte)((adler >> 8) & 0xFF));
        ms.WriteByte((byte)(adler & 0xFF));
        return ms.ToArray();
    }

    private static string EncodeAsciiHex(byte[] data) {
        var builder = new StringBuilder(data.Length * 2 + 1);
        for (int i = 0; i < data.Length; i++) {
            builder.Append(data[i].ToString("X2", System.Globalization.CultureInfo.InvariantCulture));
        }

        builder.Append('>');
        return builder.ToString();
    }

    private static uint Adler32(byte[] data) {
        const uint mod = 65521;
        uint a = 1;
        uint b = 0;
        for (int i = 0; i < data.Length; i++) {
            a = (a + data[i]) % mod;
            b = (b + a) % mod;
        }

        return (b << 16) | a;
    }
}
