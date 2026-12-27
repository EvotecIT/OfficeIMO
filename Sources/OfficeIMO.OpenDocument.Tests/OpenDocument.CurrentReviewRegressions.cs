using System.Text;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument.Testing;
using Xunit;

namespace OfficeIMO.OpenDocument.Tests;

public sealed class OpenDocumentCurrentReviewRegressionTests {
    [Fact]
    public void FontFamilySyntaxPreservesQuotedCommasAndFallbackOrder() {
        OdfFontFamilySyntax syntax = OdfFontFamilySyntax.Parse(
            "'Liberation, Sans', Arial, sans-serif");

        Assert.Equal(new[] { "Liberation, Sans", "Arial", "sans-serif" }, syntax.Families);
        Assert.Equal("Liberation, Sans", syntax.PrimaryFamily);
        Assert.True(syntax.HasFallbacks);
        Assert.Equal("\"Liberation, Sans\", Arial, sans-serif", syntax.ToString());
        Assert.False(OdfFontFamilySyntax.TryParse("'unterminated", out _));
        Assert.False(OdfFontFamilySyntax.TryParse("Arial,,sans-serif", out _));
        Assert.False(OdfFontFamilySyntax.TryParse(new string('A', 4097), out _));
    }

    [Fact]
    public void FontFacesAndParagraphLayoutResolveThroughStyleReferencesAndParents() {
        OdtDocument document = OdtDocument.Create();
        OdtParagraph paragraph = document.AddParagraph();
        OdtSpan span = paragraph.AddRun("Styled");
        OdfStyle parent = document.Styles.CreateNamed("ParagraphParent", OdfStyleFamily.Paragraph);
        parent.WritingMode = "rl-tb";
        parent.LineSpacing = OfficeLineSpacing.Multiple(1.75);
        document.Styles.CreateNamed("ParagraphChild", OdfStyleFamily.Paragraph, parent.Name);
        paragraph.StyleName = "ParagraphChild";

        OdfStyle textStyle = document.Styles.CreateNamed("ReferencedFont", OdfStyleFamily.Text);
        span.StyleName = textStyle.Name;
        XElement styleElement = document.Package.GetXml("styles.xml")
            .Descendants(OdfNamespaces.Style + "style")
            .Single(element => (string?)element.Attribute(OdfNamespaces.Style + "name") == textStyle.Name);
        styleElement.Add(new XElement(OdfNamespaces.Style + "text-properties",
            new XAttribute(OdfNamespaces.Style + "font-name", "BodyFace")));
        document.Package.GetXml("styles.xml").Root!
            .Element(OdfNamespaces.Office + "font-face-decls")!
            .Add(new XElement(OdfNamespaces.Style + "font-face",
                new XAttribute(OdfNamespaces.Style + "name", "BodyFace"),
                new XAttribute(OdfNamespaces.Svg + "font-family", "'Liberation Sans'")));
        document.Package.MarkXmlDirty("styles.xml");

        OdtDocument reopened = OdtDocument.Load(new MemoryStream(document.ToBytes()));
        OdtParagraph reopenedParagraph = reopened.Paragraphs.Single();

        Assert.Equal("rl-tb", reopenedParagraph.WritingMode);
        Assert.True(reopenedParagraph.RightToLeft);
        Assert.Equal(OfficeLineSpacing.Multiple(1.75), reopenedParagraph.LineSpacing);
        Assert.Equal("Liberation Sans", Assert.Single(reopenedParagraph.Spans).FontFamily);
    }

    [Theory]
    [InlineData("#Sales%20Data", "Sales Data")]
    [InlineData("#Section%5F1", "Section_1")]
    public void UriFragmentReferencesAreDecodedByOneCanonicalParser(string href, string expected) {
        Assert.True(OdfUriReference.TryDecodeFragment(href, out string fragment));
        Assert.Equal(expected, fragment);
        Assert.False(OdfUriReference.TryDecodeFragment("relative/path", out _));
        Assert.False(OdfUriReference.TryDecodeFragment("#broken%2", out _));
    }

    [Fact]
    public void SpreadsheetBooleanLexicalsSupportXmlSchemaNumericForms() {
        OdsDocument source = OdsDocument.Create();
        OdsSheet sheet = source.AddSheet("Data");
        sheet.Cell(0, 0).Boolean(true);
        sheet.Cell(0, 1).Boolean(false);
        OdsValidation validation = source.AddValidation("NumericBoolean", "cell-content()>0");
        validation.HelpMessage("Help", "Enter a value", display: true);
        validation.ErrorMessage("Error", "Invalid value", display: false);

        XDocument flat = source.ToFlatXml();
        XElement[] booleanCells = flat.Descendants(OdfNamespaces.Table + "table-cell")
            .Where(element => (string?)element.Attribute(OdfNamespaces.Office + "value-type") == "boolean")
            .ToArray();
        booleanCells[0].SetAttributeValue(OdfNamespaces.Office + "boolean-value", "1");
        booleanCells[1].SetAttributeValue(OdfNamespaces.Office + "boolean-value", "0");
        XElement validationElement = flat.Descendants(OdfNamespaces.Table + "content-validation").Single();
        validationElement.SetAttributeValue(OdfNamespaces.Table + "allow-empty-cell", "0");
        validationElement.Element(OdfNamespaces.Table + "help-message")!
            .SetAttributeValue(OdfNamespaces.Table + "display", "1");
        validationElement.Element(OdfNamespaces.Table + "error-message")!
            .SetAttributeValue(OdfNamespaces.Table + "display", "0");

        using var stream = new MemoryStream();
        flat.Save(stream);
        stream.Position = 0;
        OdsDocument reopened = OdsDocument.Load(stream);

        Assert.True(reopened.GetSheet("Data")!.GetValue(0, 0).AsBoolean());
        Assert.False(reopened.GetSheet("Data")!.GetValue(0, 1).AsBoolean());
        OdsValidation reopenedValidation = Assert.Single(reopened.Validations);
        Assert.False(reopenedValidation.AllowEmptyCell);
        Assert.True(reopenedValidation.ShowHelpMessage);
        Assert.False(reopenedValidation.ShowErrorMessage);
        Assert.DoesNotContain(reopened.Validate().Diagnostics, diagnostic => diagnostic.Id == "ODS103");
    }

    [Fact]
    public void SpreadsheetValidationMessagesRemainInSchemaOrderRegardlessOfSetterOrder() {
        OdsDocument source = OdsDocument.Create();
        OdsValidation validation = source.AddValidation("OrderedMessages", "cell-content()>0");
        validation.ErrorMessage("Error", "Invalid value", display: true);
        validation.HelpMessage("Help", "Enter a positive value", display: true);

        XElement validationElement = source.ToFlatXml()
            .Descendants(OdfNamespaces.Table + "content-validation")
            .Single();
        XName[] messageOrder = validationElement.Elements()
            .Where(element => element.Name == OdfNamespaces.Table + "help-message"
                || element.Name == OdfNamespaces.Table + "error-message")
            .Select(element => element.Name)
            .ToArray();

        Assert.Equal(new[] {
            OdfNamespaces.Table + "help-message",
            OdfNamespaces.Table + "error-message"
        }, messageOrder);
        Assert.True(source.Validate().IsValid);

        OdsDocument reopened = OdsDocument.Load(new MemoryStream(source.ToBytes()));
        OdsValidation actual = Assert.Single(reopened.Validations);
        Assert.Equal("Enter a positive value", actual.HelpText);
        Assert.Equal("Invalid value", actual.ErrorText);
        Assert.True(reopened.Validate().IsValid);
    }

    [Fact]
    public void TextAndPresentationTablesIncludeHeaderRowsInSourceOrder() {
        OdtDocument text = OdtDocument.Create();
        OdtTable textTable = text.AddTable(2, 1, "TextTable");
        textTable.Cell(0, 0).Text = "Text header";
        textTable.Cell(1, 0).Text = "Text body";
        WrapFirstRowAsHeader(textTable.Element);

        OdpDocument presentation = OdpDocument.Create();
        OdpTable presentationTable = presentation.AddSlide("Table").AddTable(
            OdfTestGeometry.Cm(1, 1, 8, 4), 2, 1, "PresentationTable");
        presentationTable.Cell(0, 0).Text = "Slide header";
        presentationTable.Cell(1, 0).Text = "Slide body";
        WrapFirstRowAsHeader(presentationTable.Element.Element(OdfNamespaces.Table + "table")!);

        Assert.Equal(new[] { "Text header", "Text body" }, textTable.Rows.Select(row => row.Cells[0].Text));
        Assert.Equal(new[] { "Slide header", "Slide body" }, presentationTable.Rows.Select(row => row.Cells[0].Text));
    }

    [Fact]
    public void NewOdsColumnsStayAtTableScopeWhenHeaderRowsComeFirst() {
        OdsDocument document = OdsDocument.Create();
        OdsSheet sheet = document.AddSheet("Data");
        sheet.Cell(0, 0).Text("Header");
        sheet.Cell(1, 0).Text("Body");
        XElement table = sheet.Element;
        WrapFirstRowAsHeader(table);

        _ = sheet.Column(2);

        XElement[] columns = table.Elements(OdfNamespaces.Table + "table-column").ToArray();
        Assert.Equal(3, columns.Length);
        Assert.All(columns, column => Assert.Same(table, column.Parent));
        Assert.Empty(table.Element(OdfNamespaces.Table + "table-header-rows")!
            .Elements(OdfNamespaces.Table + "table-column"));
        Assert.True(document.Validate().IsValid);
    }

    [Fact]
    public void FlatExportTreatsMissingStylesPartAsEmptyStyles() {
        OdtDocument document = OdtDocument.Create();
        document.AddParagraph("Minimal flat document");
        document.Package.RemoveEntry("styles.xml");
        using var stream = new MemoryStream();

        OdfSaveReport save = document.Save(stream, new OdfSaveOptions { Format = OdfFileFormat.FlatXml, LossPolicy = OfficeLossPolicy.Report });

        stream.Position = 0;
        OdtDocument reopened = OdtDocument.Load(stream);
        Assert.Equal("Minimal flat document", reopened.Paragraphs.Single().Text);
        Assert.DoesNotContain("styles.xml", save.RewrittenEntries);
    }

    [Fact]
    public void FlatImageExtractionPreservesSupportedMimeType() {
        byte[] webp = OfficeWebpCodec.Encode(new OfficeRasterImage(1, 1, OfficeColor.White));
        OdtDocument document = OdtDocument.Create();
        document.AddParagraph().AddImage(webp, OfficeLength.Centimeters(1), OfficeLength.Centimeters(1), new OdtImageOptions { FileName = "pixel.webp" });
        using var stream = new MemoryStream();

        document.Save(stream, new OdfSaveOptions { Format = OdfFileFormat.FlatXml, LossPolicy = OfficeLossPolicy.Report });
        stream.Position = 0;
        OdtDocument reopened = OdtDocument.Load(stream);

        OdtImage image = reopened.Paragraphs.Single().Images.Single();
        Assert.EndsWith(".webp", image.Path, StringComparison.OrdinalIgnoreCase);
        Assert.Equal(webp, image.ToBytes());
    }

    [Fact]
    public void FlatImageExtractionPreservesDeclaredTiffMedia() {
        byte[] tiff = OfficeRasterImageEncoder.Encode(
            new OfficeRasterImage(1, 1, OfficeColor.White),
            OfficeImageExportFormat.Tiff);
        OdtDocument document = OdtDocument.Create();
        document.AddParagraph().AddImage(tiff, OfficeLength.Centimeters(1), OfficeLength.Centimeters(1), new OdtImageOptions { FileName = "pixel.tif" });
        using var stream = new MemoryStream();

        document.Save(stream, new OdfSaveOptions { Format = OdfFileFormat.FlatXml, LossPolicy = OfficeLossPolicy.Report });
        stream.Position = 0;
        OdtDocument reopened = OdtDocument.Load(stream);

        OdtImage image = reopened.Paragraphs.Single().Images.Single();
        Assert.EndsWith(".tiff", image.Path, StringComparison.OrdinalIgnoreCase);
        Assert.Equal(tiff, image.ToBytes());
    }

    [Fact]
    public void ImageStorageRejectsMismatchedOrMalformedSupportedPayloads() {
        byte[] png = OfficePngWriter.Encode(new OfficeRasterImage(1, 1, OfficeColor.White));
        byte[] truncatedTiff = OfficeRasterImageEncoder.Encode(
            new OfficeRasterImage(1, 1, OfficeColor.White),
            OfficeImageExportFormat.Tiff);
        Array.Resize(ref truncatedTiff, truncatedTiff.Length - 1);
        OdtDocument document = OdtDocument.Create();

        Assert.Throws<ArgumentException>(() => document.AddParagraph().AddImage(png, OfficeLength.Centimeters(1), OfficeLength.Centimeters(1), new OdtImageOptions { FileName = "photo.tiff" }));
        Assert.Throws<ArgumentException>(() => document.AddParagraph().AddImage(truncatedTiff, OfficeLength.Centimeters(1), OfficeLength.Centimeters(1), new OdtImageOptions { FileName = "broken.tiff" }));
    }

    [Fact]
    public void FlatImageExtractionRejectsMalformedRecognizableTiffContent() {
        byte[] tiff = OfficeRasterImageEncoder.Encode(
            new OfficeRasterImage(1, 1, OfficeColor.White),
            OfficeImageExportFormat.Tiff);
        Array.Resize(ref tiff, tiff.Length - 1);
        byte[] png = OfficePngWriter.Encode(new OfficeRasterImage(1, 1, OfficeColor.White));
        OdtDocument source = OdtDocument.Create();
        source.AddParagraph().AddImage(png, OfficeLength.Centimeters(1), OfficeLength.Centimeters(1), new OdtImageOptions { FileName = "pixel.png" });
        XDocument flat = source.ToFlatXml();
        XElement imageElement = Assert.Single(flat.Descendants(OdfNamespaces.Draw + "image"));
        imageElement.SetAttributeValue(OdfNamespaces.Draw + "mime-type", "image/tiff");
        imageElement.Element(OdfNamespaces.Office + "binary-data")!.Value = Convert.ToBase64String(tiff);
        using var stream = new MemoryStream();
        flat.Save(stream);
        stream.Position = 0;

        Assert.Equal(OfficeLimitOwners.OpenDocument, Assert.Throws<OfficeInvalidFileException>(() => OdtDocument.Load(stream)).Owner);
    }

    [Fact]
    public void FlatImageExtractionNormalizesDeclaredMediaToDetectedContent() {
        byte[] png = OfficePngWriter.Encode(new OfficeRasterImage(1, 1, OfficeColor.White));
        OdtDocument source = OdtDocument.Create();
        source.AddParagraph().AddImage(png, OfficeLength.Centimeters(1), OfficeLength.Centimeters(1), new OdtImageOptions { FileName = "pixel.png" });
        XDocument flat = source.ToFlatXml();
        XElement imageElement = Assert.Single(flat.Descendants(OdfNamespaces.Draw + "image"));
        imageElement.SetAttributeValue(OdfNamespaces.Draw + "mime-type", "image/tiff");
        using var stream = new MemoryStream();
        flat.Save(stream);
        stream.Position = 0;

        OdtDocument reopened = OdtDocument.Load(stream);

        OdtImage image = reopened.Paragraphs.Single().Images.Single();
        Assert.EndsWith(".png", image.Path, StringComparison.OrdinalIgnoreCase);
        Assert.Equal(png, image.ToBytes());
    }

    [Fact]
    public void FlatImageExtractionRejectsDetectedFormatsWithoutAnOpenDocumentMapping() {
        byte[] png = OfficePngWriter.Encode(new OfficeRasterImage(1, 1, OfficeColor.White));
        byte[] icon = new byte[22 + png.Length];
        icon[2] = 1;
        icon[4] = 1;
        icon[6] = 1;
        icon[7] = 1;
        icon[10] = 1;
        icon[12] = 32;
        WriteUInt32LittleEndian(icon, 14, png.Length);
        WriteUInt32LittleEndian(icon, 18, 22);
        Buffer.BlockCopy(png, 0, icon, 22, png.Length);
        OdtDocument source = OdtDocument.Create();
        source.AddParagraph().AddImage(png, OfficeLength.Centimeters(1), OfficeLength.Centimeters(1), new OdtImageOptions { FileName = "pixel.png" });
        XDocument flat = source.ToFlatXml();
        XElement imageElement = Assert.Single(flat.Descendants(OdfNamespaces.Draw + "image"));
        imageElement.SetAttributeValue(OdfNamespaces.Draw + "mime-type", "image/png");
        imageElement.Element(OdfNamespaces.Office + "binary-data")!.Value = Convert.ToBase64String(icon);
        using var stream = new MemoryStream();
        flat.Save(stream);
        stream.Position = 0;

        Assert.Equal(OfficeLimitOwners.OpenDocument, Assert.Throws<OfficeInvalidFileException>(() => OdtDocument.Load(stream)).Owner);
    }

    [Fact]
    public void FlatSvgBinaryDataIsParsedAndReserializedBeforePackaging() {
        const string safeSvg = "<svg xmlns='http://www.w3.org/2000/svg' width='10' height='10'><rect width='10' height='10' fill='red'/></svg>";
        const string activeSvg = "<svg xmlns='http://www.w3.org/2000/svg' width='10' height='10'><script>alert(1)</script><rect width='10' height='10' fill='red' onclick='alert(2)'/></svg>";
        OdtDocument source = OdtDocument.Create();
        source.AddParagraph().AddImage(Encoding.UTF8.GetBytes(safeSvg), OfficeLength.Centimeters(1), OfficeLength.Centimeters(1), new OdtImageOptions { FileName = "shape.svg" });
        XDocument flat = source.ToFlatXml();
        XElement imageElement = Assert.Single(flat.Descendants(OdfNamespaces.Draw + "image"));
        imageElement.SetAttributeValue(OdfNamespaces.Draw + "mime-type", "image/svg+xml");
        imageElement.Element(OdfNamespaces.Office + "binary-data")!.Value =
            Convert.ToBase64String(Encoding.UTF8.GetBytes(activeSvg));
        using var stream = new MemoryStream();
        flat.Save(stream);
        stream.Position = 0;

        OdtDocument reopened = OdtDocument.Load(stream);
        string packagedSvg = Encoding.UTF8.GetString(
            reopened.Paragraphs.Single().Images.Single().ToBytes());

        Assert.Contains("<rect", packagedSvg, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("<script", packagedSvg, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("onclick", packagedSvg, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void PackageVersionFallsBackToContentPartWhenManifestVersionIsMissing() {
        OdtDocument source = OdtDocument.Create();
        source.AddParagraph("ODF 1.3");
        byte[] package = RewriteWithoutManifestVersion(source.ToBytes(), "1.3");

        OdtDocument reopened = OdtDocument.Load(new MemoryStream(package));

        Assert.Equal(OdfVersion.V1_3, reopened.Version);
        Assert.DoesNotContain(reopened.Diagnostics, diagnostic => diagnostic.Id == "ODF003");
    }

    [Fact]
    public void GraphicColorsAreHiddenWhenFillOrStrokeModeIsNone() {
        OdpDocument presentation = OdpDocument.Create();
        OdpRectangle rectangle = presentation.AddSlide("Shape").AddRectangle(
            OdfTestGeometry.Cm(1, 1, 4, 2));
        rectangle.FillColor = OfficeColor.Parse("#112233");
        rectangle.StrokeColor = OfficeColor.Parse("#445566");
        string styleName = (string)rectangle.Element.Attribute(OdfNamespaces.Draw + "style-name")!;
        XElement properties = presentation.Package.GetXml("content.xml")
            .Descendants(OdfNamespaces.Style + "style")
            .Single(style => (string?)style.Attribute(OdfNamespaces.Style + "name") == styleName)
            .Element(OdfNamespaces.Style + "graphic-properties")!;
        properties.SetAttributeValue(OdfNamespaces.Draw + "fill", "none");
        properties.SetAttributeValue(OdfNamespaces.Draw + "stroke", "none");

        Assert.Null(rectangle.FillColor);
        Assert.Null(rectangle.StrokeColor);
    }

    [Fact]
    public void PresentationBackgroundsHonorFillModeAndReferencedMasterPageLayout() {
        OdpDocument presentation = OdpDocument.Create();
        OdpMasterPage unused = presentation.AddMasterPage("Unused");
        OdpMasterPage selected = presentation.AddMasterPage("Selected");
        OdpSlide slide = presentation.AddSlide("Slide");
        slide.MasterPageName = selected.Name;
        slide.BackgroundColor = OfficeColor.Parse("#112233");

        XElement styles = presentation.Package.GetXml("styles.xml").Root!;
        XElement automatic = styles.Element(OdfNamespaces.Office + "automatic-styles")!;
        XElement[] layouts = automatic.Elements(OdfNamespaces.Style + "page-layout").ToArray();
        XElement selectedLayout = new XElement(layouts[0]);
        selectedLayout.SetAttributeValue(OdfNamespaces.Style + "name", "SelectedLayout");
        selectedLayout.Element(OdfNamespaces.Style + "page-layout-properties")!
            .SetAttributeValue(OdfNamespaces.Fo + "page-width", "40cm");
        automatic.AddFirst(selectedLayout);
        styles.Descendants(OdfNamespaces.Style + "master-page")
            .Single(element => (string?)element.Attribute(OdfNamespaces.Style + "name") == selected.Name)
            .SetAttributeValue(OdfNamespaces.Style + "page-layout-name", "SelectedLayout");
        XElement slideProperties = presentation.Package.GetXml("content.xml")
            .Descendants(OdfNamespaces.Style + "drawing-page-properties").Single();
        slideProperties.SetAttributeValue(OdfNamespaces.Draw + "fill", "none");

        Assert.Null(slide.BackgroundColor);
        Assert.Equal(40D, presentation.PageWidth.ToCentimeters(), 6);
    }

    [Fact]
    public void SpreadsheetDataStylesTolerateMissingStylesPart() {
        OdsDocument document = OdsDocument.Create();
        document.AddNumberStyle("Amount", 2);
        document.Package.RemoveEntry("styles.xml");

        Assert.Contains(document.DataStyles, style => style.Name == "Amount");
    }

    [Fact]
    public void SpreadsheetCurrencyProjectionPreservesSuffixSymbolOrder() {
        OdsDocument document = OdsDocument.Create();
        document.AddCurrencyStyle("SuffixCurrency", "EUR", 2);
        XElement style = document.Package.GetXml("content.xml")
            .Descendants(OdfNamespaces.Number + "currency-style")
            .Single(element => (string?)element.Attribute(OdfNamespaces.Style + "name") == "SuffixCurrency");
        XElement number = style.Element(OdfNamespaces.Number + "number")!;
        XElement symbol = style.Element(OdfNamespaces.Number + "currency-symbol")!;
        XElement separator = style.Element(OdfNamespaces.Number + "text")!;
        number.Remove();
        symbol.Remove();
        separator.Remove();
        style.Add(number, separator, symbol);

        OdsDataStyle projected = document.DataStyles.Single(item => item.Name == "SuffixCurrency");

        Assert.Equal("0.00 \"EUR\"", projected.ToExcelNumberFormatCode());
    }

    [Theory]
    [InlineData("true")]
    [InlineData("1")]
    public void SpreadsheetDateProjectionPreservesTextualMonthStyle(string textual) {
        OdsDocument document = OdsDocument.Create();
        document.AddDateStyle("LongDate");
        XElement style = document.Package.GetXml("content.xml")
            .Descendants(OdfNamespaces.Number + "date-style")
            .Single(element => (string?)element.Attribute(OdfNamespaces.Style + "name") == "LongDate");
        style.Element(OdfNamespaces.Number + "month")!
            .SetAttributeValue(OdfNamespaces.Number + "textual", textual);

        OdsDataStyle projected = document.DataStyles.Single(item => item.Name == "LongDate");

        Assert.Equal("yyyy-mmmm-dd", projected.ToExcelNumberFormatCode());
    }

    [Fact]
    public void SpreadsheetPercentageProjectionUsesVisiblePercentTextAsTheScalingToken() {
        OdsDocument document = OdsDocument.Create();
        document.AddPercentageStyle("Rate", decimalPlaces: 2);
        XElement style = document.Package.GetXml("content.xml")
            .Descendants(OdfNamespaces.Number + "percentage-style")
            .Single(element => (string?)element.Attribute(OdfNamespaces.Style + "name") == "Rate");
        style.Element(OdfNamespaces.Number + "text")!.Value = " % ";

        OdsDataStyle projected = document.DataStyles.Single(item => item.Name == "Rate");

        Assert.Equal("0.00 % ", projected.ToExcelNumberFormatCode());
    }

    [Fact]
    public void SpreadsheetPercentageProjectionRejectsSignlessStylesInsteadOfInventingAGlyph() {
        OdsDocument document = OdsDocument.Create();
        document.AddPercentageStyle("Rate", decimalPlaces: 2);
        XElement style = document.Package.GetXml("content.xml")
            .Descendants(OdfNamespaces.Number + "percentage-style")
            .Single(element => (string?)element.Attribute(OdfNamespaces.Style + "name") == "Rate");
        style.Element(OdfNamespaces.Number + "text")!.Value = " percent";

        OdsDataStyle projected = document.DataStyles.Single(item => item.Name == "Rate");

        Assert.False(projected.TryGetExcelNumberFormatCode(out _));
        Assert.Throws<InvalidOperationException>(() => projected.ToExcelNumberFormatCode());
    }

    [Fact]
    public void SpreadsheetValidationMessagesRoundTripOdfWhitespaceElements() {
        OdsDocument document = OdsDocument.Create();
        OdsValidation validation = document.AddValidation("Message", "cell-content()>0");
        validation.HelpMessage("Input", "Enter  value\tbefore\nafter");

        OdsValidation reopened = OdsDocument.Load(new MemoryStream(document.ToBytes())).Validations.Single();

        Assert.Equal("Enter  value\tbefore\nafter", reopened.HelpText);
    }

    [Fact]
    public void SpreadsheetMergeValidationIncludesHeaderRows() {
        OdsDocument document = OdsDocument.Create();
        OdsSheet sheet = document.AddSheet("Data");
        sheet.Cell(0, 0).Text("Anchor");
        sheet.Cell(0, 1).Text("Not covered");
        XElement row = sheet.Element.Elements(OdfNamespaces.Table + "table-row").Single();
        row.Elements(OdfNamespaces.Table + "table-cell").First()
            .SetAttributeValue(OdfNamespaces.Table + "number-columns-spanned", 2);
        row.Remove();
        sheet.Element.Add(new XElement(OdfNamespaces.Table + "table-header-rows", row));

        Assert.Contains(document.Validate().Diagnostics, diagnostic => diagnostic.Id == "ODS104");
    }

    [Fact]
    public void DrawableNamesDoNotSatisfyMissingStyleReferences() {
        OdtDocument document = OdtDocument.Create();
        document.AddParagraph("Styled");
        XDocument content = document.Package.GetXml("content.xml");
        content.Descendants(OdfNamespaces.Text + "p").Single()
            .SetAttributeValue(OdfNamespaces.Text + "style-name", "Missing");
        content.Descendants(OdfNamespaces.Office + "text").Single().Add(
            new XElement(OdfNamespaces.Draw + "frame", new XAttribute(OdfNamespaces.Draw + "name", "Missing")));

        Assert.Contains(document.Validate().Diagnostics, diagnostic => diagnostic.Id == "ODF200" &&
            diagnostic.Message.IndexOf("Missing", StringComparison.Ordinal) >= 0);
    }

    [Fact]
    public void ExcelFormatProjectionBoundsMinimumIntegerAndFractionalSecondPlaceholders() {
        OdsDocument numberDocument = OdsDocument.Create();
        numberDocument.AddNumberStyle("Number", 0);
        XDocument numberFlat = numberDocument.ToFlatXml();
        numberFlat.Descendants(OdfNamespaces.Number + "number").Single()
            .SetAttributeValue(OdfNamespaces.Number + "min-integer-digits", int.MaxValue);
        using var numberStream = new MemoryStream();
        numberFlat.Save(numberStream);
        numberStream.Position = 0;
        OdsDataStyle numberStyle = Assert.Single(OdsDocument.Load(numberStream).DataStyles);

        OdsDocument timeDocument = OdsDocument.Create();
        timeDocument.AddTimeStyle("Time");
        XDocument timeFlat = timeDocument.ToFlatXml();
        timeFlat.Descendants(OdfNamespaces.Number + "seconds").Single()
            .SetAttributeValue(OdfNamespaces.Number + "decimal-places", int.MaxValue);
        using var timeStream = new MemoryStream();
        timeFlat.Save(timeStream);
        timeStream.Position = 0;
        OdsDataStyle timeStyle = Assert.Single(OdsDocument.Load(timeStream).DataStyles);

        Assert.False(numberStyle.TryGetExcelNumberFormatCode(out _));
        Assert.False(timeStyle.TryGetExcelNumberFormatCode(out _));
    }

    [Fact]
    public void ExcelFormatProjectionPreservesWeekdaysAndRejectsUnsupportedDateComponents() {
        OdsDocument weekdayDocument = OdsDocument.Create();
        weekdayDocument.AddDateStyle("Weekday");
        XDocument weekdayFlat = weekdayDocument.ToFlatXml();
        XElement weekdayStyle = weekdayFlat.Descendants(OdfNamespaces.Number + "date-style").Single();
        weekdayStyle.RemoveNodes();
        weekdayStyle.Add(new XElement(OdfNamespaces.Number + "day-of-week",
            new XAttribute(OdfNamespaces.Number + "style", "long")));
        using var weekdayStream = new MemoryStream();
        weekdayFlat.Save(weekdayStream);
        weekdayStream.Position = 0;
        OdsDataStyle weekday = Assert.Single(OdsDocument.Load(weekdayStream).DataStyles);

        OdsDocument unsupportedDocument = OdsDocument.Create();
        unsupportedDocument.AddDateStyle("Week");
        XDocument unsupportedFlat = unsupportedDocument.ToFlatXml();
        XElement unsupportedStyle = unsupportedFlat.Descendants(OdfNamespaces.Number + "date-style").Single();
        unsupportedStyle.RemoveNodes();
        unsupportedStyle.Add(new XElement(OdfNamespaces.Number + "week-of-year"));
        using var unsupportedStream = new MemoryStream();
        unsupportedFlat.Save(unsupportedStream);
        unsupportedStream.Position = 0;
        OdsDataStyle unsupported = Assert.Single(OdsDocument.Load(unsupportedStream).DataStyles);

        Assert.Equal("dddd", weekday.ToExcelNumberFormatCode());
        Assert.False(unsupported.TryGetExcelNumberFormatCode(out _));
    }

    [Fact]
    public void ExcelFormatProjectionRejectsLocalizedTextualDateComponents() {
        OdsDocument document = OdsDocument.Create();
        document.AddDateStyle("Localized");
        XDocument flat = document.ToFlatXml();
        XElement style = flat.Descendants(OdfNamespaces.Number + "date-style").Single();
        style.SetAttributeValue(OdfNamespaces.Number + "language", "pl");
        style.SetAttributeValue(OdfNamespaces.Number + "country", "PL");
        style.RemoveNodes();
        style.Add(new XElement(OdfNamespaces.Number + "month",
            new XAttribute(OdfNamespaces.Number + "style", "long"),
            new XAttribute(OdfNamespaces.Number + "textual", true)));
        using var stream = new MemoryStream();
        flat.Save(stream);
        stream.Position = 0;

        OdsDataStyle localized = Assert.Single(OdsDocument.Load(stream).DataStyles);

        Assert.False(localized.TryGetExcelNumberFormatCode(out _));
        Assert.Throws<InvalidOperationException>(() => localized.ToExcelNumberFormatCode());
    }

    [Theory]
    [InlineData("short")]
    [InlineData("long")]
    public void ExcelFormatProjectionRejectsMinutesWithoutTimeContext(string styleName) {
        OdsDocument document = OdsDocument.Create();
        document.AddTimeStyle("MinuteOnly");
        XDocument flat = document.ToFlatXml();
        XElement style = flat.Descendants(OdfNamespaces.Number + "time-style").Single();
        style.RemoveNodes();
        style.Add(new XElement(OdfNamespaces.Number + "minutes",
            new XAttribute(OdfNamespaces.Number + "style", styleName)));
        using var stream = new MemoryStream();
        flat.Save(stream);
        stream.Position = 0;

        OdsDataStyle minuteOnly = Assert.Single(OdsDocument.Load(stream).DataStyles);

        Assert.False(minuteOnly.TryGetExcelNumberFormatCode(out _));
        Assert.Throws<InvalidOperationException>(() => minuteOnly.ToExcelNumberFormatCode());
    }

    [Fact]
    public void ExcelFormatProjectionUsesElapsedComponentsForNonTruncatingTimeStyles() {
        OdsDocument document = OdsDocument.Create();
        document.AddTimeStyle("Elapsed");
        XDocument flat = document.ToFlatXml();
        flat.Descendants(OdfNamespaces.Number + "time-style").Single()
            .SetAttributeValue(OdfNamespaces.Number + "truncate-on-overflow", false);
        using var stream = new MemoryStream();
        flat.Save(stream);
        stream.Position = 0;

        OdsDataStyle elapsed = Assert.Single(OdsDocument.Load(stream).DataStyles);

        Assert.Equal("[h]:mm:ss", elapsed.ToExcelNumberFormatCode());
    }

    [Fact]
    public void ExcelFormatProjectionUsesElapsedMinutesWhenHoursAreNotAuthored() {
        OdsDocument document = OdsDocument.Create();
        document.AddTimeStyle("ElapsedMinutes");
        XDocument flat = document.ToFlatXml();
        XElement style = flat.Descendants(OdfNamespaces.Number + "time-style").Single();
        style.SetAttributeValue(OdfNamespaces.Number + "truncate-on-overflow", false);
        style.RemoveNodes();
        style.Add(new XElement(OdfNamespaces.Number + "minutes",
            new XAttribute(OdfNamespaces.Number + "style", "long")));
        using var stream = new MemoryStream();
        flat.Save(stream);
        stream.Position = 0;

        OdsDataStyle elapsed = Assert.Single(OdsDocument.Load(stream).DataStyles);

        Assert.Equal("[m]", elapsed.ToExcelNumberFormatCode());
    }

    [Fact]
    public void AnnotationTextReadsNestedListsAndReplacingTextRemovesTheOldBlockBody() {
        OdsDocument document = OdsDocument.Create();
        OdsAnnotation annotation = document.AddSheet("Data").Cell(0, 0).AddAnnotation("Original", "Alice");
        XElement element = document.Package.GetXml("content.xml")
            .Descendants(OdfNamespaces.Office + "annotation").Single();
        element.Elements(OdfNamespaces.Text + "p").Remove();
        element.Add(
            new XElement(OdfNamespaces.Text + "p", "Intro"),
            new XElement(OdfNamespaces.Text + "list",
                new XElement(OdfNamespaces.Text + "list-item",
                    new XElement(OdfNamespaces.Text + "p", "First")),
                new XElement(OdfNamespaces.Text + "list-item",
                    new XElement(OdfNamespaces.Text + "p", "Second"),
                    new XElement(OdfNamespaces.Text + "list",
                        new XElement(OdfNamespaces.Text + "list-item",
                            new XElement(OdfNamespaces.Text + "p", "Nested"))))));

        Assert.Equal("Intro\nFirst\nSecond\nNested", annotation.Text);

        annotation.Text = "Replacement";

        Assert.Equal("Replacement", annotation.Text);
        Assert.Empty(element.Elements(OdfNamespaces.Text + "list"));
        Assert.Equal("Alice", annotation.Creator);
    }

    [Theory]
    [InlineData("scientific-number")]
    [InlineData("fraction")]
    public void ExcelFormatProjectionRejectsUnsupportedNumericComponents(string componentName) {
        OdsDocument document = OdsDocument.Create();
        document.AddNumberStyle("Unsupported", 0);
        XDocument flat = document.ToFlatXml();
        XElement style = flat.Descendants(OdfNamespaces.Number + "number-style").Single();
        style.RemoveNodes();
        style.Add(new XElement(OdfNamespaces.Number + componentName));
        using var stream = new MemoryStream();
        flat.Save(stream);
        stream.Position = 0;

        OdsDataStyle unsupported = Assert.Single(OdsDocument.Load(stream).DataStyles);

        Assert.False(unsupported.TryGetExcelNumberFormatCode(out _));
    }

    [Fact]
    public void OptionalDecimalPlacesOfAScientificNumberStayOptional() {
        OdsDocument document = OdsDocument.Create();
        OdsDataStyle style = document.AddNumberStyle("Scientific", 0);
        style.Element.ReplaceNodes(new XElement(OdfNamespaces.Number + "scientific-number",
            new XAttribute(OdfNamespaces.Number + "min-integer-digits", "1"), new XAttribute(OdfNamespaces.Number + "decimal-places", "3"),
            new XAttribute(OdfNamespaces.Number + "min-decimal-places", "1"), new XAttribute(OdfNamespaces.Number + "min-exponent-digits", "2")));

        Assert.Equal("0.0##E+00", style.ToExcelNumberFormatCode());

        // A color counts towards the length that Excel allows.
        style.Element.ReplaceNodes(new XElement(OdfNamespaces.Number + "number", new XAttribute(OdfNamespaces.Number + "min-integer-digits", "255")),
            new XElement(OdfNamespaces.Style + "text-properties", new XAttribute(OdfNamespaces.Fo + "color", "#ff0000")));
        Assert.False(style.TryGetExcelNumberFormatCode(out _));
    }

    [Fact]
    public void TransparentTextBackgroundStopsParentStyleInheritance() {
        OdtDocument document = OdtDocument.Create();
        OdfStyle parent = document.Styles.CreateNamed("ParentText", OdfStyleFamily.Text);
        parent.TextBackgroundColor = OfficeColor.Parse("#FF0000");
        OdfStyle child = document.Styles.CreateNamed("ChildText", OdfStyleFamily.Text, parent.Name);
        child.TextBackgroundColor = OfficeColor.Parse("#000000");
        child.Element.Element(OdfNamespaces.Style + "text-properties")!
            .SetAttributeValue(OdfNamespaces.Fo + "background-color", "transparent");
        OdtSpan span = document.AddParagraph().AddRun("Not highlighted");
        span.StyleName = child.Name;

        Assert.Equal(OfficeColor.Parse("#FF0000"), parent.TextBackgroundColor);
        Assert.Null(child.TextBackgroundColor);
        Assert.Null(span.BackgroundColor);
    }

    [Fact]
    public void TransparentCellBackgroundStopsParentStyleInheritance() {
        OdsDocument document = OdsDocument.Create();
        OdfStyle parent = document.Styles.CreateNamed("ParentCell", OdfStyleFamily.TableCell);
        parent.BackgroundColor = OfficeColor.Parse("#00FF00");
        OdfStyle child = document.Styles.CreateNamed("ChildCell", OdfStyleFamily.TableCell, parent.Name);
        child.BackgroundColor = OfficeColor.Parse("#000000");
        child.Element.Element(OdfNamespaces.Style + "table-cell-properties")!
            .SetAttributeValue(OdfNamespaces.Fo + "background-color", "transparent");
        OdsCell cell = document.AddSheet("Data").Cell(0, 0);
        cell.StyleName = child.Name;

        Assert.Null(cell.BackgroundColor);
    }

    [Fact]
    public void EffectiveTextFormattingExposesNonSolidDecorationVariants() {
        OdtDocument document = OdtDocument.Create();
        OdfStyle style = document.Styles.CreateNamed("Decorated", OdfStyleFamily.Text);
        style.Underline = true;
        style.Strikethrough = true;
        XElement properties = style.Element.Element(OdfNamespaces.Style + "text-properties")!;
        properties.SetAttributeValue(OdfNamespaces.Style + "text-underline-style", "wave");
        properties.SetAttributeValue(OdfNamespaces.Style + "text-line-through-style", "dotted");
        OdtSpan span = document.AddParagraph().AddRun("Decorated");
        span.StyleName = style.Name;

        Assert.True(span.Underline);
        Assert.True(span.Strikethrough);
        Assert.Equal(OfficeTextDecorationStyle.Wavy, span.UnderlineStyle);
        Assert.Equal(OfficeTextDecorationStyle.Dotted, span.StrikethroughStyle);
    }

    private static void WrapFirstRowAsHeader(XElement table) {
        XElement firstRow = table.Elements(OdfNamespaces.Table + "table-row").First();
        XElement secondRow = firstRow.ElementsAfterSelf(OdfNamespaces.Table + "table-row").First();
        firstRow.Remove();
        secondRow.AddBeforeSelf(new XElement(OdfNamespaces.Table + "table-header-rows", firstRow));
    }

    private static void WriteUInt32LittleEndian(byte[] bytes, int offset, int value) {
        bytes[offset] = (byte)value;
        bytes[offset + 1] = (byte)(value >> 8);
        bytes[offset + 2] = (byte)(value >> 16);
        bytes[offset + 3] = (byte)(value >> 24);
    }

    private static byte[] RewriteWithoutManifestVersion(byte[] sourceBytes, string partVersion) {
        return OdfTestPackageRewriter.Rewrite(sourceBytes, (name, bytes) => {
            if (name == "META-INF/manifest.xml") {
                XDocument manifest = XDocument.Parse(Encoding.UTF8.GetString(bytes));
                manifest.Root!.Attribute(OdfNamespaces.Manifest + "version")?.Remove();
                manifest.Root.Elements(OdfNamespaces.Manifest + "file-entry")
                    .First(element => (string?)element.Attribute(OdfNamespaces.Manifest + "full-path") == "/")
                    .Attribute(OdfNamespaces.Manifest + "version")?.Remove();
                bytes = Encoding.UTF8.GetBytes(manifest.ToString(SaveOptions.DisableFormatting));
            } else if (name == "content.xml") {
                XDocument content = XDocument.Parse(Encoding.UTF8.GetString(bytes));
                content.Root!.SetAttributeValue(OdfNamespaces.Office + "version", partVersion);
                bytes = Encoding.UTF8.GetBytes(content.ToString(SaveOptions.DisableFormatting));
            }
            return bytes;
        });
    }
}
