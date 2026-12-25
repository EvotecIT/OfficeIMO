using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenDocument;
using Xunit;

namespace OfficeIMO.OpenDocument.Converters.Tests;

public sealed class WordOdtAlternateHeaderFooterTests {
    [Fact]
    public void WebpCopyBudgetMeasuresTheEmbeddedPng() {
        byte[] webp = Convert.FromBase64String(
            "UklGRgABAABXRUJQVlA4IPQAAADwBwCdASowACAAPm0qk0akIiGhMBqoAIANiWkABDuf7d5Avgz2AP4Z/Mt8Y/U1b3F7oCPeUJ20vuIJxhq77xO2pkuCcZjIRQAA/v9pZT9N517DnvIflMGq11CYlv/lj//PoWZgar6aFjJ7DgZpw31hql/c3+6gxpUqlAFtr559b2gA5slzNshR6BYM1vKemNd4j9aWdwR6r1N2JXD+EJz1XX/EQ6o/5rX+kT+K61+YVqdGKv9KeR/ggDb/8sGFHdID2I2O+vYNBnjG4CBr5684cCmjSLu+8R0WPzEzgXYZ50v2plIKMfg/Bid25Sfqvum8AAAA");
        Assert.True(OfficeImagePngConverter.TryConvertToPng(webp, out byte[] png));
        Assert.True(png.Length > webp.Length);
        OdtDocument source = OdtDocument.Create();
        source.AddParagraph().AddImage(webp, OfficeLength.Centimeters(1), OfficeLength.Centimeters(1), new OdtImageOptions { FileName = "image.webp" });

        OdfConversionResult<WordDocument> omitted = source.ConvertToWordWithEvidence(
            new OdtWordExportOptions { MaxTotalImageBytes = png.Length - 1 });
        using (WordDocument word = omitted.Value) {
            Assert.Empty(WordPackageXml.OpenSaved(word).MainDocumentPart!.ImageParts);
        }
        Assert.Contains(omitted.Report.Mappings, mapping => mapping.Feature == "images" &&
            mapping.Status == OdfConversionMappingStatus.Skipped);

        OdfConversionResult<WordDocument> included = source.ConvertToWordWithEvidence(
            new OdtWordExportOptions { MaxTotalImageBytes = png.Length });
        using WordDocument includedWord = included.Value;
        Assert.Equal(png.Length, Assert.Single(WordPackageXml.OpenSaved(includedWord).MainDocumentPart!.ImageParts).GetStream().Length);
    }

    [Fact]
    public void FailedImageCopyDoesNotConsumeTheNextImageAllowance() {
        byte[] png = Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=");
        OdtDocument source = OdtDocument.Create();
        source.AddParagraph().AddImage(png, OfficeLength.Centimeters(1), OfficeLength.Centimeters(1), new OdtImageOptions { FileName = "invalid-dimensions.png" })
            .Element.SetAttributeValue(OdfNamespaces.Svg + "width", "1%");
        source.AddParagraph().AddImage(png, OfficeLength.Centimeters(1), OfficeLength.Centimeters(1), new OdtImageOptions { FileName = "valid.png" });

        OdfConversionResult<WordDocument> conversion = source.ConvertToWordWithEvidence(
            new OdtWordExportOptions { MaxTotalImageBytes = png.Length });
        using WordDocument word = conversion.Value;
        Assert.Single(WordPackageXml.OpenSaved(word).MainDocumentPart!.ImageParts);
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "images" &&
            mapping.Status == OdfConversionMappingStatus.Skipped && mapping.Count == 1);
    }

    [Fact]
    public void AlternateHeaderImagesShareTheDocumentCopyBudget() {
        byte[] png = Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=");
        OdtDocument source = OdtDocument.Create();
        source.AddParagraph().AddImage(png, OfficeLength.Centimeters(1), OfficeLength.Centimeters(1), new OdtImageOptions { FileName = "body.png" });
        OdtParagraph header = source.PageLayout.EnsureFirstHeader().AddParagraph();
        OdtImage image = header.AddImage(png, OfficeLength.Centimeters(1), OfficeLength.Centimeters(1), new OdtImageOptions { FileName = "header.png" });
        header.Element.Add(new XElement(image.Element));
        source.Package.MarkXmlDirty("styles.xml");

        OdfConversionResult<WordDocument> conversion = source.ConvertToWordWithEvidence(
            new OdtWordExportOptions { MaxTotalImageBytes = png.Length });
        using WordDocument word = conversion.Value;
        Assert.Single(WordPackageXml.OpenSaved(word).MainDocumentPart!.ImageParts);
        Assert.DoesNotContain(word.Sections[0].PageSetup.FirstPageHeader.Paragraphs.SelectMany(paragraph => paragraph.GetRuns()),
            run => run.IsImage);
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "images" &&
            mapping.Status == OdfConversionMappingStatus.Skipped && mapping.Count == 2);
    }

    [Fact]
    public void HeaderFallbackReportsImageLossWhenTheCopyBudgetIsFull() {
        byte[] png = Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=");
        OdtDocument source = OdtDocument.Create();
        source.PageLayout.Header.AddParagraph().AddImage(png, OfficeLength.Centimeters(1), OfficeLength.Centimeters(1), new OdtImageOptions { FileName = "header.png" });
        source.PageLayout.EnsureFirstFooter();

        OdfConversionResult<WordDocument> conversion = source.ConvertToWordWithEvidence(
            new OdtWordExportOptions { MaxTotalImageBytes = png.Length });
        using WordDocument word = conversion.Value;
        Assert.Contains(word.Sections[0].PageSetup.Header.Paragraphs.SelectMany(paragraph => paragraph.GetRuns()),
            run => run.IsImage);
        Assert.DoesNotContain(word.Sections[0].PageSetup.FirstPageHeader.Paragraphs.SelectMany(paragraph => paragraph.GetRuns()),
            run => run.IsImage);
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "images" &&
            mapping.Status == OdfConversionMappingStatus.Skipped && mapping.Count == 1);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void PageMarginsStayWhenOnlyAFirstOrEvenPageHasAHeaderAndFooter(bool firstPage) {
        using WordDocument word = WordDocument.Create();
        word.AddParagraph("Body");
        WordPageSetup setup = word.Sections[0].PageSetup;
        setup.Margins.Top = OfficeLength.Points(72);
        setup.Margins.Bottom = OfficeLength.Points(90);
        setup.Margins.HeaderDistance = setup.Margins.FooterDistance = OfficeLength.Points(36);
        if (firstPage) setup.DifferentFirstPage = true; else setup.DifferentOddAndEvenPages = true;
        (firstPage ? setup.FirstPageHeader : setup.EvenPageHeader).AddParagraph("Header");
        (firstPage ? setup.FirstPageFooter : setup.EvenPageFooter).AddParagraph("Footer");
        OdtDocument odt = word.ToOdt();
        // Other programs turn the default header and footer off instead of leaving them empty.
        odt.PageLayout.Header.IsDisplayed = odt.PageLayout.Footer.IsDisplayed = false;

        using WordDocument result = odt.ToWord();

        Assert.Equal(new[] { 72D, 90D, 36D, 36D }, new[] { result.Sections[0].PageSetup.Margins.Top, result.Sections[0].PageSetup.Margins.Bottom,
            result.Sections[0].PageSetup.Margins.HeaderDistance, result.Sections[0].PageSetup.Margins.FooterDistance }.Select(length => length!.Value.ToPoints()));
    }

    [Fact]
    public void WordFirstAndEvenStoriesRoundTripThroughNativeOdt() {
        using WordDocument word = WordDocument.Create();
        word.AddParagraph("Body");
        WordSection section = word.Sections[0];
        _ = section.PageSetup.Header;
        section.PageSetup.DifferentFirstPage = true;
        section.PageSetup.DifferentOddAndEvenPages = true;
        section.PageSetup.Header.AddParagraph("Odd header");
        section.PageSetup.Footer.AddParagraph("Odd footer");
        section.PageSetup.FirstPageHeader.AddParagraph("First header");
        section.PageSetup.FirstPageFooter.AddParagraph("First footer");
        section.PageSetup.EvenPageHeader.AddParagraph("Even header");
        section.PageSetup.EvenPageFooter.AddParagraph("Even footer");

        OdfConversionResult<OdtDocument> conversion = word.ConvertToOdtWithEvidence();
        OdtDocument odt = OdtDocument.Load(new MemoryStream(conversion.Value.ToBytes()));
        Assert.Equal("Odd header", Assert.Single(odt.PageLayout.Header.Paragraphs).Text);
        Assert.Equal("Odd footer", Assert.Single(odt.PageLayout.Footer.Paragraphs).Text);
        Assert.Equal("First header", Assert.Single(odt.PageLayout.FirstHeader!.Paragraphs).Text);
        Assert.Equal("First footer", Assert.Single(odt.PageLayout.FirstFooter!.Paragraphs).Text);
        Assert.Equal("Even header", Assert.Single(odt.PageLayout.LeftHeader!.Paragraphs).Text);
        Assert.Equal("Even footer", Assert.Single(odt.PageLayout.LeftFooter!.Paragraphs).Text);
        Assert.DoesNotContain(conversion.Report.Mappings, mapping => mapping.Feature == "alternate-headers-footers" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported);
        word.ConvertToOdtWithEvidence(new WordOdtExportOptions {
            LossPolicy = OfficeLossPolicy.Fail
        });

        using WordDocument reopened = WordDocument.Load(new MemoryStream(odt.ToWord().ToBytes()));
        WordSection roundTrip = reopened.Sections[0];
        Assert.True(roundTrip.PageSetup.DifferentFirstPage);
        Assert.True(roundTrip.PageSetup.DifferentOddAndEvenPages);
        Assert.Equal("Odd header", Assert.Single(roundTrip.PageSetup.Header.Paragraphs).Text);
        Assert.Equal("First header", Assert.Single(roundTrip.PageSetup.FirstPageHeader.Paragraphs).Text);
        Assert.Equal("Even header", Assert.Single(roundTrip.PageSetup.EvenPageHeader.Paragraphs).Text);
        Assert.Equal("Odd footer", Assert.Single(roundTrip.PageSetup.Footer.Paragraphs).Text);
        Assert.Equal("First footer", Assert.Single(roundTrip.PageSetup.FirstPageFooter.Paragraphs).Text);
        Assert.Equal("Even footer", Assert.Single(roundTrip.PageSetup.EvenPageFooter.Paragraphs).Text);
        odt.ConvertToWordWithEvidence(new OdtWordExportOptions {
            LossPolicy = OfficeLossPolicy.Fail
        }).Value.Dispose();
    }

    [Fact]
    public void EmptyFirstAndLeftVariantsSuppressDefaultStoryAfterWordConversion() {
        OdtDocument odt = OdtDocument.Create();
        odt.AddParagraph("Body");
        odt.PageLayout.Header.AddParagraph("Ordinary header");
        odt.PageLayout.EnsureFirstHeader();
        odt.PageLayout.EnsureLeftHeader();

        using WordDocument word = odt.ToWord();
        WordSection section = word.Sections[0];
        Assert.True(section.PageSetup.DifferentFirstPage);
        Assert.True(section.PageSetup.DifferentOddAndEvenPages);
        Assert.Equal("Ordinary header", Assert.Single(section.PageSetup.Header.Paragraphs).Text);
        Assert.DoesNotContain(section.PageSetup.FirstPageHeader.Paragraphs, paragraph => !string.IsNullOrEmpty(paragraph.Text));
        Assert.DoesNotContain(section.PageSetup.EvenPageHeader.Paragraphs, paragraph => !string.IsNullOrEmpty(paragraph.Text));
    }

    [Fact]
    public void AlternateHeaderKeepsItsTableInWord() {
        OdtDocument odt = OdtDocument.Create();
        odt.AddParagraph("Body");
        odt.PageLayout.EnsureFirstHeader().AddParagraph("Visible first header");
        XElement firstHeader = odt.Package.GetXml("styles.xml")
            .Descendants(OdfNamespaces.Style + "header-first").Single();
        firstHeader.Add(new XElement(OdfNamespaces.Table + "table",
            new XElement(OdfNamespaces.Table + "table-row",
                new XElement(OdfNamespaces.Table + "table-cell",
                    new XElement(OdfNamespaces.Text + "p", "Table text")))));
        odt.Package.MarkXmlDirty("styles.xml");

        OdfConversionResult<WordDocument> conversion = odt.ConvertToWordWithEvidence();
        using WordDocument word = conversion.Value;
        Assert.Equal("Visible first header", Assert.Single(word.Sections[0].PageSetup.FirstPageHeader.Paragraphs).Text);
        Assert.Equal("Table text", Assert.Single(word.Sections[0].PageSetup.FirstPageHeader.Tables).Rows[0].Cells[0].Paragraphs[0].Text);
        Assert.False(conversion.Report.HasLoss);
    }

    [Fact]
    public void ExplicitlyDisabledWordFirstPageDoesNotReplaceDefaultHeader() {
        using WordDocument authored = WordDocument.Create();
        authored.AddParagraph("Body");
        WordSection section = authored.Sections[0];
        section.PageSetup.Header.AddParagraph("Default header");
        section.PageSetup.DifferentFirstPage = true;
        section.PageSetup.FirstPageHeader.AddParagraph("Dormant first header");

        using var stream = new MemoryStream();
        byte[] packageBytes = authored.ToBytes();
        stream.Write(packageBytes, 0, packageBytes.Length);
        stream.Position = 0;
        using (WordprocessingDocument package = WordprocessingDocument.Open(stream, true)) {
            SectionProperties properties = package.MainDocumentPart!.Document!.Body!.Descendants<SectionProperties>().Single();
            properties.GetFirstChild<TitlePage>()!.Val = false;
            package.MainDocumentPart.Document!.Save();
        }
        using WordDocument source = WordDocument.Load(new MemoryStream(stream.ToArray()));
        Assert.False(source.Sections[0].PageSetup.DifferentFirstPage);
        OdfConversionResult<OdtDocument> conversion = source.ConvertToOdtWithEvidence();
        Assert.Equal("Default header", Assert.Single(conversion.Value.PageLayout.Header.Paragraphs).Text);
        Assert.Null(conversion.Value.PageLayout.FirstHeader);
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "alternate-headers-footers" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported);
        source.Sections[0].PageSetup.DifferentFirstPage = true;
        Assert.True(source.Sections[0].PageSetup.DifferentFirstPage);
        using WordprocessingDocument reenabled = WordprocessingDocument.Open(new MemoryStream(source.ToBytes()), false);
        Assert.Single(reenabled.MainDocumentPart!.Document!.Body!.Descendants<TitlePage>());
    }

    [Fact]
    public void WordOddEvenSettingWithMissingEvenPartsEmitsBlankLeftStories() {
        using WordDocument authored = WordDocument.Create();
        authored.AddParagraph("Body");
        WordSection section = authored.Sections[0];
        section.PageSetup.Header.AddParagraph("Odd header");
        section.PageSetup.Footer.AddParagraph("Odd footer");
        section.PageSetup.DifferentOddAndEvenPages = true;

        using var stream = new MemoryStream();
        byte[] packageBytes = authored.ToBytes();
        stream.Write(packageBytes, 0, packageBytes.Length);
        stream.Position = 0;
        using (WordprocessingDocument package = WordprocessingDocument.Open(stream, true)) {
            SectionProperties properties = package.MainDocumentPart!.Document!.Body!.Descendants<SectionProperties>().Single();
            foreach (HeaderReference reference in properties.Elements<HeaderReference>()
                         .Where(reference => reference.Type?.Value == HeaderFooterValues.Even).ToList()) reference.Remove();
            foreach (FooterReference reference in properties.Elements<FooterReference>()
                         .Where(reference => reference.Type?.Value == HeaderFooterValues.Even).ToList()) reference.Remove();
            package.MainDocumentPart.Document!.Save();
        }
        using WordDocument source = WordDocument.Load(new MemoryStream(stream.ToArray()));
        Assert.False(source.Sections[0].PageSetup.DifferentOddAndEvenPages);
        Assert.True(source.Inspect().Sections[0].DocumentOddEvenSettingEnabled);
        OdtDocument odt = source.ToOdt();
        Assert.Equal("Odd header", Assert.Single(odt.PageLayout.Header.Paragraphs).Text);
        Assert.Equal("Odd footer", Assert.Single(odt.PageLayout.Footer.Paragraphs).Text);
        Assert.Empty(odt.PageLayout.LeftHeader!.Paragraphs);
        Assert.Empty(odt.PageLayout.LeftFooter!.Paragraphs);
    }

    [Fact]
    public void HiddenOdtStoriesDoNotBecomeVisibleInWord() {
        OdtDocument source = OdtDocument.Create();
        source.AddParagraph("Body");
        source.PageLayout.Header.AddParagraph("Hidden default");
        source.PageLayout.Header.IsDisplayed = false;
        source.PageLayout.EnsureFirstHeader().AddParagraph("Hidden first");
        source.PageLayout.FirstHeader!.IsDisplayed = false;
        source.PageLayout.EnsureLeftHeader().AddParagraph("Hidden even");
        source.PageLayout.LeftHeader!.IsDisplayed = false;

        OdfConversionResult<WordDocument> conversion = source.ConvertToWordWithEvidence();
        using WordDocument word = conversion.Value;
        Assert.True(word.Sections[0].PageSetup.DifferentFirstPage);
        Assert.True(word.Sections[0].PageSetup.DifferentOddAndEvenPages);
        Assert.DoesNotContain(word.Sections[0].PageSetup.Header.Paragraphs, paragraph => !string.IsNullOrEmpty(paragraph.Text));
        Assert.DoesNotContain(word.Sections[0].PageSetup.FirstPageHeader.Paragraphs, paragraph => !string.IsNullOrEmpty(paragraph.Text));
        Assert.DoesNotContain(word.Sections[0].PageSetup.EvenPageHeader.Paragraphs, paragraph => !string.IsNullOrEmpty(paragraph.Text));
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "hidden-header-footer-content" &&
            mapping.Status == OdfConversionMappingStatus.Skipped && mapping.Count == 3);
        Assert.Throws<OdfConversionLossException>(() => source.ConvertToWordWithEvidence(new OdtWordExportOptions {
            LossPolicy = OfficeLossPolicy.Fail
        }));
    }

    [Fact]
    public void MissingOdtAlternateUsesItsDefaultHeaderOrFooter() {
        OdtDocument source = OdtDocument.Create();
        source.AddParagraph("Body");
        source.PageLayout.Header.AddParagraph("Default header");
        source.PageLayout.Footer.AddParagraph("Default footer");
        source.PageLayout.EnsureFirstHeader().AddParagraph("First header");
        source.PageLayout.EnsureLeftFooter().AddParagraph("Even footer");

        using WordDocument word = WordDocument.Load(new MemoryStream(source.ToWord().ToBytes()));
        WordSection section = word.Sections[0];
        Assert.True(section.PageSetup.DifferentFirstPage);
        Assert.True(section.PageSetup.DifferentOddAndEvenPages);
        Assert.Equal("First header", Assert.Single(section.PageSetup.FirstPageHeader.Paragraphs).Text);
        Assert.Equal("Default footer", Assert.Single(section.PageSetup.FirstPageFooter.Paragraphs).Text);
        Assert.Equal("Default header", Assert.Single(section.PageSetup.EvenPageHeader.Paragraphs).Text);
        Assert.Equal("Even footer", Assert.Single(section.PageSetup.EvenPageFooter.Paragraphs).Text);
        source.ConvertToWordWithEvidence(new OdtWordExportOptions {
            LossPolicy = OfficeLossPolicy.Fail
        }).Value.Dispose();

        OdtDocument reverse = OdtDocument.Create();
        reverse.AddParagraph("Body");
        reverse.PageLayout.Header.AddParagraph("Default header");
        reverse.PageLayout.Footer.AddParagraph("Default footer");
        reverse.PageLayout.EnsureFirstFooter().AddParagraph("First footer");
        reverse.PageLayout.EnsureLeftHeader().AddParagraph("Even header");
        using WordDocument reversed = WordDocument.Load(new MemoryStream(reverse.ToWord().ToBytes()));
        Assert.Equal("Default header", Assert.Single(reversed.Sections[0].PageSetup.FirstPageHeader.Paragraphs).Text);
        Assert.Equal("First footer", Assert.Single(reversed.Sections[0].PageSetup.FirstPageFooter.Paragraphs).Text);
        Assert.Equal("Even header", Assert.Single(reversed.Sections[0].PageSetup.EvenPageHeader.Paragraphs).Text);
        Assert.Equal("Default footer", Assert.Single(reversed.Sections[0].PageSetup.EvenPageFooter.Paragraphs).Text);
    }

    [Fact]
    public void FirstPageStoriesCannotBeSavedAsOdf13() {
        OdtDocument source = OdtDocument.Create();
        source.AddParagraph("Body");
        source.PageLayout.EnsureFirstHeader().AddParagraph("First page");

        Assert.Throws<InvalidOperationException>(() => source.ToBytes(new OdfSaveOptions {
            CompatibilityProfile = OdfCompatibilityProfile.Odf13
        }));
        Assert.NotEmpty(source.ToBytes());

        OdtDocument older = OdtDocument.Load(new MemoryStream(OdtDocument.Create().ToBytes(
            new OdfSaveOptions { CompatibilityProfile = OdfCompatibilityProfile.Odf13 })));
        older.PageLayout.EnsureFirstFooter().AddParagraph("First footer");
        Assert.Throws<InvalidOperationException>(() => older.ToBytes(new OdfSaveOptions {
            CompatibilityProfile = OdfCompatibilityProfile.PreserveSource
        }));
        Assert.Throws<InvalidOperationException>(() => older.ToFlatXml());
        using var flatStream = new MemoryStream();
        Assert.Throws<InvalidOperationException>(() => older.Save(flatStream, new OdfSaveOptions { Format = OdfFileFormat.FlatXml, LossPolicy = OfficeLossPolicy.Report }));
        Assert.Equal(0, flatStream.Length);
        string flatPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".fodt");
        Assert.Throws<InvalidOperationException>(() => older.Save(flatPath, new OdfSaveOptions { Format = OdfFileFormat.FlatXml, LossPolicy = OfficeLossPolicy.Report }));
        Assert.False(File.Exists(flatPath));
    }

    [Fact]
    public void FallbackHeaderDoesNotDoubleCountSourceHyperlink() {
        OdtDocument source = OdtDocument.Create();
        source.AddParagraph("Body");
        source.PageLayout.Header.AddParagraph().AddHyperlink("Link", "https://example.test/");
        source.PageLayout.EnsureFirstFooter().AddParagraph("First footer");

        OdfConversionResult<WordDocument> conversion = source.ConvertToWordWithEvidence();
        using WordDocument target = conversion.Value;
        Assert.Equal("Link", target.Sections[0].PageSetup.FirstPageHeader.Paragraphs.Single().Text);
        Assert.Contains(conversion.Report.ForFeature("hyperlinks"), mapping =>
            mapping.Status == OdfConversionMappingStatus.Converted && mapping.Count == 1);
    }

    [Fact]
    public void AlternateHeadingKeepsItsWordHeadingStyle() {
        OdtDocument source = OdtDocument.Create();
        source.AddParagraph("Body");
        source.PageLayout.EnsureFirstHeader();
        XElement first = source.Package.GetXml("styles.xml")
            .Descendants(OdfNamespaces.Style + "header-first").Single();
        first.Add(new XElement(OdfNamespaces.Text + "h",
            new XAttribute(OdfNamespaces.Text + "outline-level", "2"), "Heading"));
        source.Package.MarkXmlDirty("styles.xml");

        OdfConversionResult<WordDocument> conversion = source.ConvertToWordWithEvidence();
        using WordDocument target = conversion.Value;
        Assert.Equal(WordParagraphStyle.Heading2,
            target.Sections[0].PageSetup.FirstPageHeader.Paragraphs.Single().Style);
    }

    [Fact]
    public void OutlineLevelTenReportsApproximationInBodyAndFirstHeader() {
        OdtDocument source = OdtDocument.Create();
        source.AddHeading("Body heading", 10);
        source.PageLayout.EnsureFirstHeader().AddHeading("Header heading", 10);

        OdfConversionResult<WordDocument> conversion = source.ConvertToWordWithEvidence();
        using WordDocument target = conversion.Value;
        Assert.Equal(WordParagraphStyle.Heading9,
            target.Sections[0].PageSetup.FirstPageHeader.Paragraphs.Single().Style);
        Assert.Contains(conversion.Report.ForFeature("heading-levels"), mapping =>
            mapping.Status == OdfConversionMappingStatus.Approximated && mapping.Count == 2);
        Assert.Throws<OdfConversionLossException>(() => source.ConvertToWordWithEvidence(
            new OdtWordExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
    }

    [Fact]
    public void WordHeadingInFirstHeaderKeepsItsOdtOutlineLevel() {
        using WordDocument source = WordDocument.Create();
        source.AddParagraph("Body");
        WordSection section = source.Sections[0];
        _ = section.PageSetup.Header;
        section.PageSetup.DifferentFirstPage = true;
        WordParagraph heading = section.PageSetup.FirstPageHeader.AddParagraph("Heading");
        heading.Style = WordParagraphStyle.Heading2;

        OdtDocument target = source.ToOdt();
        Assert.Equal(2, target.PageLayout.FirstHeader!.Paragraphs.Single().HeadingLevel);
        Assert.Contains(target.Package.GetXml("styles.xml").Descendants(OdfNamespaces.Text + "h"),
            element => (string?)element.Attribute(OdfNamespaces.Text + "outline-level") == "2");
    }

    [Fact]
    public void FallbackHeaderDoesNotDoubleCountUnsupportedSourceNote() {
        OdtDocument source = OdtDocument.Create();
        source.AddParagraph("Body");
        source.PageLayout.Header.AddParagraph().AddFootnote("Header note");
        source.PageLayout.EnsureFirstFooter().AddParagraph("First footer");

        OdfConversionResult<WordDocument> conversion = source.ConvertToWordWithEvidence();
        using WordDocument target = conversion.Value;
        Assert.Contains(conversion.Report.ForFeature("note-headers-footers"), mapping =>
            mapping.Status == OdfConversionMappingStatus.Unsupported && mapping.Count == 1);
    }

    [Fact]
    public void BasicFieldInFirstHeaderIsMappedWithoutFalseSourceLoss() {
        OdtDocument source = OdtDocument.Create();
        source.AddParagraph("Body");
        source.PageLayout.EnsureFirstHeader().AddParagraph().AddField(OdtFieldKind.PageNumber, "7");

        OdfConversionResult<WordDocument> conversion = source.ConvertToWordWithEvidence();
        using WordDocument target = conversion.Value;
        Assert.DoesNotContain(conversion.Report.ForFeature("source-text-fields"), mapping =>
            mapping.Status == OdfConversionMappingStatus.Unsupported);
        Assert.Contains(conversion.Report.ForFeature("fields"), mapping =>
            mapping.Status == OdfConversionMappingStatus.Converted && mapping.Count == 1);
    }

    [Fact]
    public void EmptyLaterDefaultHeaderIsReportedAsLoss() {
        using WordDocument source = WordDocument.Create();
        source.AddParagraph("Body");
        source.Sections[0].PageSetup.Header.AddParagraph("First section");
        WordSection later = source.AddSection();
        later.AddParagraph("Later body");
        _ = later.PageSetup.Header;

        OdfConversionResult<OdtDocument> conversion = source.ConvertToOdtWithEvidence();
        Assert.Contains(conversion.Report.ForFeature("section-headers-footers"), mapping =>
            mapping.Status == OdfConversionMappingStatus.Skipped && mapping.Count >= 1);
        Assert.Throws<OdfConversionLossException>(() => source.ConvertToOdtWithEvidence(new WordOdtExportOptions {
            LossPolicy = OfficeLossPolicy.Fail
        }));
    }

    [Fact]
    public void LaterFirstPageSettingWithoutExplicitPartsIsReportedAsLoss() {
        using WordDocument source = WordDocument.Create();
        source.AddParagraph("First body");
        source.Sections[0].PageSetup.Header.AddParagraph("Odd header");
        WordSection later = source.AddSection();
        later.AddParagraph("Second body");
        later.PageSetup.DifferentFirstPage = true;

        OdfConversionResult<OdtDocument> conversion = source.ConvertToOdtWithEvidence();
        Assert.Contains(conversion.Report.ForFeature("alternate-headers-footers"), mapping =>
            mapping.Status == OdfConversionMappingStatus.Unsupported);
        Assert.Throws<OdfConversionLossException>(() => source.ConvertToOdtWithEvidence(
            new WordOdtExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
    }

    [Fact]
    public void EvenPageNumberRestartIsReportedBeforeAlternateStoryConversion() {
        using WordDocument source = WordDocument.Create();
        source.AddParagraph("Body");
        WordSection section = source.Sections[0];
        _ = section.PageSetup.Header;
        section.PageSetup.DifferentOddAndEvenPages = true;
        section.PageSetup.Header.AddParagraph("Odd header");
        section.PageSetup.EvenPageHeader.AddParagraph("Even header");
        section.AddPageNumbering(startNumber: 2);

        OdfConversionResult<OdtDocument> conversion = source.ConvertToOdtWithEvidence();
        Assert.Contains(conversion.Report.ForFeature("page-numbering"), mapping =>
            mapping.Status == OdfConversionMappingStatus.Unsupported && mapping.Count == 1);
        Assert.Throws<OdfConversionLossException>(() => source.ConvertToOdtWithEvidence(
            new WordOdtExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
    }

    [Fact]
    public void LaterSectionRestartAtOneIsReportedAsLoss() {
        using WordDocument source = WordDocument.Create();
        source.AddParagraph("First body");
        WordSection later = source.AddSection();
        later.AddParagraph("Second body");
        later.AddPageNumbering(startNumber: 1);

        OdfConversionResult<OdtDocument> conversion = source.ConvertToOdtWithEvidence();
        Assert.Contains(conversion.Report.ForFeature("page-numbering"), mapping =>
            mapping.Status == OdfConversionMappingStatus.Unsupported && mapping.Count == 1);
        Assert.Throws<OdfConversionLossException>(() => source.ConvertToOdtWithEvidence(
            new WordOdtExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
    }

    [Fact]
    public void InheritedEvenHeaderInLaterSectionIsNotAnotherLostStory() {
        using WordDocument authored = WordDocument.Create();
        authored.AddParagraph("Body");
        _ = authored.Sections[0].PageSetup.Header;
        authored.Sections[0].PageSetup.DifferentOddAndEvenPages = true;
        authored.Sections[0].PageSetup.EvenPageHeader.AddParagraph("Even header");
        WordSection later = authored.AddSection();
        later.AddParagraph("Later body");

        using var stream = new MemoryStream();
        byte[] bytes = authored.ToBytes();
        stream.Write(bytes, 0, bytes.Length);
        stream.Position = 0;
        using (WordprocessingDocument package = WordprocessingDocument.Open(stream, true)) {
            SectionProperties[] sections = package.MainDocumentPart!.Document!.Body!
                .Descendants<SectionProperties>().ToArray();
            Assert.Equal(2, sections.Length);
            foreach (HeaderReference reference in sections[1].Elements<HeaderReference>().ToArray())
                reference.Remove();
            foreach (FooterReference reference in sections[1].Elements<FooterReference>().ToArray())
                reference.Remove();
            package.MainDocumentPart.Document.Save();
        }

        using WordDocument source = WordDocument.Load(new MemoryStream(stream.ToArray()));
        var inherited = source.Inspect().Sections[1];
        Assert.NotNull(inherited.EvenHeader);
        Assert.False(inherited.HasExplicitEvenHeader);
        OdfConversionResult<OdtDocument> conversion = source.ConvertToOdtWithEvidence();
        Assert.DoesNotContain(conversion.Report.ForFeature("alternate-headers-footers"), mapping =>
            mapping.Status == OdfConversionMappingStatus.Unsupported);
        var first = source.Inspect().Sections[0];
        int firstStoryBlocks = new[] { first.DefaultHeader, first.DefaultFooter, first.FirstHeader,
                first.FirstFooter, first.EvenHeader, first.EvenFooter }
            .Where(part => part != null).Sum(part => part!.Elements.Count);
        OdfConversionResult<OdtDocument> omitted = source.ConvertToOdtWithEvidence(
            new WordOdtExportOptions { IncludeHeadersAndFooters = false });
        Assert.Equal(firstStoryBlocks, Assert.Single(omitted.Report.ForFeature("headers-footers")).Count);
    }
}
